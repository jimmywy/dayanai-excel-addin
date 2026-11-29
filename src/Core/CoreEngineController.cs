using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Windows.Forms;
using Microsoft.Office.Core;
using Excel = Microsoft.Office.Interop.Excel;

namespace DataPrism.ExcelAddin
{
    /// <summary>
    /// Unencrypted Direct-Load Core Business Engine for DataPrism Excel COM Add-in.
    /// </summary>
    public class CoreEngineController : ICoreEngineBridge
    {
        private Excel.Application _excelApp;
        private IRibbonUI _ribbon;
        private DataPrismTaskPaneControl _taskPaneControl;
        private readonly List<DataPrismTaskPaneControl> _taskPaneControls = new List<DataPrismTaskPaneControl>();

        private sealed class WorkbookSession
        {
            public string Key;
            public readonly Dictionary<string, SheetReportBinding> BindingsBySheet = new Dictionary<string, SheetReportBinding>(StringComparer.OrdinalIgnoreCase);
            public readonly UniversalUndoManager UndoMgr = new UniversalUndoManager();
        }

        private readonly Dictionary<string, AnalysisDataset> _datasets = new Dictionary<string, AnalysisDataset>(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, WorkbookSession> _sessionsByWbKey = new Dictionary<string, WorkbookSession>(StringComparer.OrdinalIgnoreCase);
        private readonly WorkbookSession _fallbackSession = new WorkbookSession { Key = "__FALLBACK__" };
        private Dictionary<string, SemanticCommentEntry> _commentsMap = new Dictionary<string, SemanticCommentEntry>(StringComparer.OrdinalIgnoreCase);
        private readonly List<SystemLogMessage> _logs = new List<SystemLogMessage>();
        private int _undoCaptureDepth = 0;
        private int _isRenderingGrid = 0;
        private bool _commentsVisible = false;

        // Strong references to CommandBarButton event sinks so GC never collects them
        private readonly List<CommandBarButton> _ctxButtons = new List<CommandBarButton>();

        private static string GetWorkbookKey(Excel.Workbook wb)
        {
            if (wb == null) return "__FALLBACK__";
            try
            {
                string full = wb.FullName ?? "";
                if (!string.IsNullOrEmpty(full)) return "WB_" + full.ToUpperInvariant();
                string nm = wb.Name ?? "";
                if (!string.IsNullOrEmpty(nm)) return "WB_" + nm.ToUpperInvariant();
            }
            catch { }
            return "__FALLBACK__";
        }

        private WorkbookSession GetSessionForWorkbook(Excel.Workbook wb)
        {
            if (wb == null) return _fallbackSession;
            string key = GetWorkbookKey(wb);
            WorkbookSession s;
            if (!_sessionsByWbKey.TryGetValue(key, out s))
            {
                s = new WorkbookSession { Key = key };
                _sessionsByWbKey[key] = s;
            }
            return s;
        }

        private Excel.Workbook SafeActiveWorkbook()
        {
            try
            {
                if (_excelApp != null && _excelApp.Workbooks.Count > 0) return _excelApp.ActiveWorkbook;
            }
            catch { }
            return null;
        }

        private WorkbookSession ActiveSession
        {
            get { return GetSessionForWorkbook(SafeActiveWorkbook()); }
        }

        private Dictionary<string, SheetReportBinding> _bindingsBySheet
        {
            get { return ActiveSession.BindingsBySheet; }
        }

        private UniversalUndoManager _undoMgr
        {
            get { return ActiveSession.UndoMgr; }
        }

        #region ICoreEngineBridge Lifecycle & Dispatch

        public void InitializeHost(Excel.Application excelApp, IRibbonUI ribbon)
        {
            _excelApp = excelApp;
            _ribbon = ribbon;
            try
            {
                _commentsMap = PersistenceStore.LoadComments();
                AiOfficeAndCrossSheetEngine.BeforeWorkbookMutationHook = RecordUndoSnapshot;
                if (_excelApp != null)
                {
                    _excelApp.SheetActivate += OnExcelSheetActivate;
                    _excelApp.SheetSelectionChange += OnExcelSheetSelectionChange;
                    _excelApp.SheetBeforeRightClick += OnExcelSheetBeforeRightClick;
                    _excelApp.SheetChange += OnExcelSheetChange;
                    _excelApp.WorkbookBeforeClose += OnExcelWorkbookBeforeClose;
                }
                Log("SUCCESS", "核心引擎初始化", "数棱智析原生多维分析与大岩AI核心已直接加载就绪（免加密版）。");
            }
            catch (Exception ex)
            {
                Log("ERROR", "核心初始化", ex.Message);
            }
        }

        private void OnExcelWorkbookBeforeClose(Excel.Workbook wb, ref bool cancel)
        {
            if (cancel || wb == null) return;
            try
            {
                string key = GetWorkbookKey(wb);
                _sessionsByWbKey.Remove(key);
            }
            catch { }
        }

        public void BeginCompoundUndo(string actionTitle, bool captureAllRawSheets)
        {
            RecordUndoSnapshot(actionTitle, captureAllRawSheets);
            _undoCaptureDepth++;
        }

        public void EndCompoundUndo()
        {
            if (_undoCaptureDepth > 0) _undoCaptureDepth--;
        }

        private void RecordUndoSnapshot(string actionTitle, bool captureAllRawSheets)
        {
            if (_undoCaptureDepth > 0 || _excelApp == null) return;
            try
            {
                Excel.Workbook wb = SafeActiveWorkbook();
                WorkbookSession sess = GetSessionForWorkbook(wb);
                sess.UndoMgr.RecordBeforeActionForWorkbook(_excelApp, wb, sess.Key, sess.BindingsBySheet, _commentsMap, actionTitle, captureAllRawSheets);
            }
            catch { }
        }

        private void RecordUndoSnapshot(string actionTitle)
        {
            RecordUndoSnapshot(actionTitle, false);
        }

        private void RestoreUniversalState(WorkbookSession session, Excel.Workbook wb, UniversalWorkbookState st)
        {
            if (session == null || st == null || wb == null || _excelApp == null) return;
            if (!string.IsNullOrEmpty(st.WorkbookKey) && !string.Equals(st.WorkbookKey, session.Key, StringComparison.OrdinalIgnoreCase))
            {
                return;
            }
            bool prevAlerts = _excelApp.DisplayAlerts;
            bool prevUpdating = _excelApp.ScreenUpdating;
            _excelApp.DisplayAlerts = false;
            _excelApp.ScreenUpdating = false;
            _undoCaptureDepth++;
            try
            {
                HashSet<string> targetSheets = new HashSet<string>(st.SheetOrder, StringComparer.OrdinalIgnoreCase);
                for (int i = 0; i < st.SheetOrder.Count; i++)
                {
                    string sName = st.SheetOrder[i];
                    if (AiOfficeAndCrossSheetEngine.FindSheet(wb, sName) == null)
                    {
                        Excel.Worksheet recreated = (Excel.Worksheet)wb.Worksheets.Add(Type.Missing, wb.Worksheets[wb.Worksheets.Count], Type.Missing, Type.Missing);
                        try { recreated.Name = sName; } catch { }
                    }
                }

                List<Excel.Worksheet> toDelete = new List<Excel.Worksheet>();
                foreach (Excel.Worksheet ws in wb.Worksheets)
                {
                    if (targetSheets.Count > 0 && !targetSheets.Contains(ws.Name))
                    {
                        toDelete.Add(ws);
                    }
                }
                for (int i = 0; i < toDelete.Count; i++)
                {
                    if (wb.Worksheets.Count > 1)
                    {
                        try { toDelete[i].Delete(); } catch { }
                    }
                }

                _commentsMap.Clear();
                foreach (KeyValuePair<string, SemanticCommentEntry> kv in st.Comments)
                {
                    _commentsMap[kv.Key] = kv.Value;
                }
                PersistenceStore.SaveComments(_commentsMap);

                session.BindingsBySheet.Clear();
                foreach (KeyValuePair<string, BoundSheetStateCopy> kv in st.BoundSheets)
                {
                    SheetReportBinding restoredBinding = kv.Value.ToBinding();
                    restoredBinding.WorkbookSessionId = session.Key;
                    Excel.Worksheet bWs = AiOfficeAndCrossSheetEngine.FindSheet(wb, kv.Key);
                    if (bWs != null)
                    {
                        restoredBinding.SheetName = bWs.Name;
                        restoredBinding.SheetCodeName = SafeGetCodeName(bWs);
                        session.BindingsBySheet[bWs.Name] = restoredBinding;
                        PersistenceStore.PersistPlanningDeltas(restoredBinding.DatasetId, restoredBinding.SavedPlanningDeltaBySemanticKey);
                        AnalysisDataset ds = GetDataset(restoredBinding.DatasetId);
                        if (ds != null)
                        {
                            _isRenderingGrid++;
                            try
                            {
                                ComputedGridResult computed = OlapAndPlanningEngine.ComputeGrid(ds, restoredBinding);
                                ExcelSheetRenderer.RenderGridToWorksheet(bWs, computed, restoredBinding, _commentsMap);
                            }
                            finally { _isRenderingGrid--; }
                        }
                    }
                }

                foreach (KeyValuePair<string, RawSheetSnapshot> kv in st.RawSheets)
                {
                    if (session.BindingsBySheet.ContainsKey(kv.Key)) continue;
                    Excel.Worksheet rWs = AiOfficeAndCrossSheetEngine.FindSheet(wb, kv.Key);
                    if (rWs != null && kv.Value != null)
                    {
                        kv.Value.RestoreToWorksheet(rWs);
                    }
                }

                if (!string.IsNullOrEmpty(st.ActiveSheetName))
                {
                    Excel.Worksheet actWs = AiOfficeAndCrossSheetEngine.FindSheet(wb, st.ActiveSheetName);
                    if (actWs != null) ((Excel._Worksheet)actWs).Activate();
                }

                if (_excelApp.ActiveWindow != null)
                {
                    try
                    {
                        _excelApp.ActiveWindow.FreezePanes = false;
                        if (st.FreezePanes && st.SplitRow > 0)
                        {
                            _excelApp.ActiveWindow.SplitRow = st.SplitRow;
                            _excelApp.ActiveWindow.SplitColumn = st.SplitColumn;
                            _excelApp.ActiveWindow.FreezePanes = true;
                        }
                    }
                    catch { }
                }
            }
            finally
            {
                _undoCaptureDepth--;
                _excelApp.ScreenUpdating = prevUpdating;
                _excelApp.DisplayAlerts = prevAlerts;
            }
            RefreshAllTaskPanes();
            if (_ribbon != null) _ribbon.Invalidate();
        }

        public void ShutdownHost()
        {
            try
            {
                AiOfficeAndCrossSheetEngine.BeforeWorkbookMutationHook = null;
                RemoveCustomContextMenu();
                if (_excelApp != null)
                {
                    _excelApp.SheetActivate -= OnExcelSheetActivate;
                    _excelApp.SheetSelectionChange -= OnExcelSheetSelectionChange;
                    _excelApp.SheetBeforeRightClick -= OnExcelSheetBeforeRightClick;
                    _excelApp.SheetChange -= OnExcelSheetChange;
                    _excelApp.WorkbookBeforeClose -= OnExcelWorkbookBeforeClose;
                }
                _sessionsByWbKey.Clear();
            }
            catch { }
        }

        public void SetRibbon(IRibbonUI ribbon)
        {
            _ribbon = ribbon;
        }

        public void MountTaskPaneUI(Control hostContainer, int selectTabIndex)
        {
            if (hostContainer == null) return;
            if (hostContainer.InvokeRequired)
            {
                hostContainer.Invoke(new MethodInvoker(delegate { MountTaskPaneUI(hostContainer, selectTabIndex); }));
                return;
            }
            DataPrismTaskPaneControl paneCtrl = null;
            for (int i = 0; i < hostContainer.Controls.Count; i++)
            {
                paneCtrl = hostContainer.Controls[i] as DataPrismTaskPaneControl;
                if (paneCtrl != null) break;
            }
            if (paneCtrl == null)
            {
                paneCtrl = new DataPrismTaskPaneControl();
                paneCtrl.Dock = DockStyle.Fill;
                paneCtrl.AttachController(this);
                hostContainer.Controls.Clear();
                hostContainer.Controls.Add(paneCtrl);
            }
            if (!_taskPaneControls.Contains(paneCtrl))
            {
                _taskPaneControls.Add(paneCtrl);
            }
            _taskPaneControl = paneCtrl;
            paneCtrl.ApplyFieldDescriptionsVisibility(FieldLogicExplainer.FieldDescriptionsEnabled);
            paneCtrl.RefreshFromBinding();
            paneCtrl.SelectTabIndex(selectTabIndex);
        }

        public Bitmap GetRibbonIcon(string controlId)
        {
            switch (controlId)
            {
                case "mnuInsertDs": return RibbonIconRenderer.GetIcon("insert_ds");
                case "btnRefreshMain": return RibbonIconRenderer.GetIcon("refresh_all");
                case "btnUndo1":
                case "btnUndo2":
                case "btnUndo3":
                case "btnUndoStep": return RibbonIconRenderer.GetIcon("undo");
                case "btnRedo1":
                case "btnRedo2":
                case "btnRedo3":
                case "btnRedoStep": return RibbonIconRenderer.GetIcon("redo");
                case "btnResetStart1":
                case "btnResetStart2": return RibbonIconRenderer.GetIcon("nav_reset_start");
                case "btnMessages": return RibbonIconRenderer.GetIcon("messages");
                case "btnQueryProps": return RibbonIconRenderer.GetIcon("query_props");
                case "mnuPrompts": return RibbonIconRenderer.GetIcon("prompts");
                case "mnuFilter": return RibbonIconRenderer.GetIcon("filter");
                case "mnuSort": return RibbonIconRenderer.GetIcon("sort");
                case "mnuHierarchy": return RibbonIconRenderer.GetIcon("hierarchy");
                case "mnuCalc": return RibbonIconRenderer.GetIcon("calc");
                case "mnuZeroSuppress": return RibbonIconRenderer.GetIcon("zero_suppress");
                case "mnuReportJump": return RibbonIconRenderer.GetIcon("report_jump");
                case "btnDesDrill": return RibbonIconRenderer.GetIcon("drill_detail");
                case "btnDesSwitchMode": return RibbonIconRenderer.GetIcon("switch_view");
                case "btnDesFilterBlock": return RibbonIconRenderer.GetIcon("filter");
                case "btnThemeBlue": return RibbonIconRenderer.GetIcon("theme_blue");
                case "btnThemeGreen": return RibbonIconRenderer.GetIcon("theme_green");
                case "btnThemeGray": return RibbonIconRenderer.GetIcon("theme_gray");
                case "btnFreezeHeader": return RibbonIconRenderer.GetIcon("freeze_panes");
                case "btnUnfreezeHeader": return RibbonIconRenderer.GetIcon("unfreeze_panes");
                case "btnStaticSnapshot": return RibbonIconRenderer.GetIcon("static_copy");
                case "mnuMembers": return RibbonIconRenderer.GetIcon("member");
                case "mnuMeasures": return RibbonIconRenderer.GetIcon("measure");
                case "mnuTotals": return RibbonIconRenderer.GetIcon("totals");
                case "btnSaveComments": return RibbonIconRenderer.GetIcon("save_comment");
                case "btnNewComment": return RibbonIconRenderer.GetIcon("new_comment");
                case "btnDelComment": return RibbonIconRenderer.GetIcon("del_comment");
                case "btnToggleComments": return RibbonIconRenderer.GetIcon("toggle_comment");
                case "btnPlanSave": return RibbonIconRenderer.GetIcon("save_data");
                case "btnPlanRecalc": return RibbonIconRenderer.GetIcon("recalc");
                case "btnPlanLock": return RibbonIconRenderer.GetIcon("lock");
                case "mnuWorkStatus": return RibbonIconRenderer.GetIcon("work_status");
                case "btnPlanDisplayMode": return RibbonIconRenderer.GetIcon("plan_display");
                case "btnPlanEditMode": return RibbonIconRenderer.GetIcon("plan_edit");
                case "mnuPlanBack": return RibbonIconRenderer.GetIcon("plan_back");
                case "btnTogglePanelMain": return RibbonIconRenderer.GetIcon("design_panel");
                case "tbtnPauseRefresh": return RibbonIconRenderer.GetIcon("pause_refresh");
                case "tbtnFieldDesc": return RibbonIconRenderer.GetIcon("toggle_comment");

                // Tab 3: 大岩AI (AI Office & Cross-Sheet)
                case "btnAiAgentDialog": return RibbonIconRenderer.GetIcon("ai_agent_chat");
                case "btnSqlStepDebug": return RibbonIconRenderer.GetIcon("sql_step_debug");
                case "btnAiConfigDirect": return RibbonIconRenderer.GetIcon("ai_api_settings");
                case "btnAiAssistant": return RibbonIconRenderer.GetIcon("ai_assistant");
                case "mnuAiStarter": return RibbonIconRenderer.GetIcon("ai_spark");
                case "btnAiNlFormula": return RibbonIconRenderer.GetIcon("ai_formula");
                case "btnAiExplainFormula": return RibbonIconRenderer.GetIcon("ai_explain");
                case "btnAiDiagnoseErrors": return RibbonIconRenderer.GetIcon("ai_doctor");
                case "btnCsSmartLookup": return RibbonIconRenderer.GetIcon("cross_lookup");
                case "btnCsMergeSheets": return RibbonIconRenderer.GetIcon("cross_merge");
                case "mnuCsTools": return RibbonIconRenderer.GetIcon("cross_reconcile");

                default: return RibbonIconRenderer.GetIcon("default");
            }
        }

        public bool GetPauseRefreshPressed()
        {
            SheetReportBinding b = GetActiveBinding();
            return b != null && b.PauseRefresh;
        }

        public void DispatchRibbonAction(string controlId, bool togglePressed, bool isToggle)
        {
            if (isToggle && controlId == "tbtnPauseRefresh")
            {
                OnTogglePauseRefresh(togglePressed);
                return;
            }
            if (isToggle && controlId == "tbtnFieldDesc")
            {
                SetFieldDescriptionsEnabled(togglePressed);
                return;
            }

            switch (controlId)
            {
                // Group 1: 数据源
                case "btnDsBuiltin": ActionInsertBuiltinModel(); break;
                case "btnDsCleanCurrent": ActionOpenLocalGovernanceWizard(); break;
                case "btnDsPickAnySheet": ActionPickAnySheetAndGovern(); break;
                case "btnDsDemoMessy": CreateAndGovernMessyDemoSheet(); break;
                case "btnDsCsvFile": OnBtnImportCsvFile(); break;
                case "btnDsMysql": ActionOpenMysqlDialog(); break;
                case "btnDsUnbind": OnBtnUnbindSheet(); break;
                case "btnRefreshMain":
                case "btnRefreshAllSub": OnBtnRefreshAll(); break;
                case "btnRefreshActive": ActionRefreshActive(); break;
                case "btnResetDs": OnBtnResetLayout(); break;

                // Group 2: 回退与恢复 (全页签通用回退/重做/恢复初始)
                case "btnUndo1":
                case "btnUndo2":
                case "btnUndo3":
                case "btnUndoStep": UndoActiveReport(); break;
                case "btnRedo1":
                case "btnRedo2":
                case "btnRedo3":
                case "btnRedoStep": RedoActiveReport(); break;
                case "btnResetStart1":
                case "btnResetStart2":
                case "btnBackToStart": BackToInitialState(); break;
                case "btnMessages": NativeDialogs.ShowMessagesDialog(_logs); break;
                case "btnQueryProps": OnBtnShowQueryProperties(); break;

                // Group 3: 多维导航与分析
                case "btnOpenPrompts": OnBtnOpenPrompts(); break;
                case "btnClearPrompts": OnBtnResetPrompts(); break;
                case "btnFilterMember": OnBtnFilterByMember(); break;
                case "btnKeepSelected": ActionKeepSelectedMember(false); break;
                case "btnKeepAndRemoveAxis": ActionKeepSelectedMember(true); break;
                case "btnExcludeSelected": ActionExcludeSelectedMember(); break;
                case "btnClearCurrentDimFilter": ActionClearSelectedDimensionFilter(); break;
                case "btnCondTop5": ApplyConditionTopN(5, false); break;
                case "btnCondBottom5": ApplyConditionTopN(5, true); break;
                case "btnFilterMeasure": OnBtnFilterByMeasure(); break;
                case "btnClearMeasureCondition": ActionClearMeasureCondition(); break;
                case "btnClearAllFilters": ClearAllFiltersAndConditions(); break;
                case "btnSortAsc": ActionSort(true); break;
                case "btnSortDesc": ActionSort(false); break;
                case "btnSortClear": ActionClearSort(); break;
                case "btnHierExpand": ExpandHierarchyActiveReport(); break;
                case "btnHierCollapse": CollapseHierarchyActiveReport(); break;
                case "btnRemoveCurrentDim": ActionRemoveSelectedDrilldown(); break;
                case "btnHierCompact": OnBtnToggleCompactHierarchy(); break;
                case "btnSwapAxes": SwapAxesActiveReport(); break;
                case "btnAddCalc": ActionOpenCustomCalcDialog(); break;
                case "btnRemoveCalcCol": ActionRemoveCustomCalcColumns(); break;
                case "btnDynPct": SetDynCalc(DynamicCalcKind.PctOfColTotal); break;
                case "btnDynRank": SetDynCalc(DynamicCalcKind.RankDesc); break;
                case "btnDynRunSum": SetDynCalc(DynamicCalcKind.RunningSum); break;
                case "btnDynNorm100": SetDynCalc(DynamicCalcKind.NormalizeFirstRow100); break;
                case "btnDynNone": ActionClearDynamicCalc(); break;
                case "btnAlertRuleOn": ActionOpenAlertThresholdDialog(); break;
                case "btnAlertRuleOff": ApplyAlertRule(0, 0, false); break;

                // Group 4: 显示与零值
                case "btnZeroRows": SetZeroSuppression("ROWS"); break;
                case "btnZeroRowsCols": SetZeroSuppression("ROWS_AND_COLS"); break;
                case "btnZeroNone": SetZeroSuppression("NONE"); break;
                case "btnMemText": SetMemberDisplay(MemberDisplayMode.TextOnly); break;
                case "btnMemKey": SetMemberDisplay(MemberDisplayMode.KeyOnly); break;
                case "btnMemKeyText": SetMemberDisplay(MemberDisplayMode.KeyAndText); break;
                case "btnMemTextKey": SetMemberDisplay(MemberDisplayMode.TextAndKey); break;
                case "btnFmtStd2": SetMeasureFormat("STANDARD", 2); break;
                case "btnFmtInt0": SetMeasureFormat("STANDARD", 0); break;
                case "btnFmtCurr": SetMeasureFormat("CURRENCY", 2); break;
                case "btnScale1": ActionSetScalingDivisor(1.0); break;
                case "btnScale1k": ActionSetScalingDivisor(1000.0); break;
                case "btnScale1w": ActionSetScalingDivisor(10000.0); break;
                case "btnToggleColTotal": OnBtnToggleGrandTotal(); break;
                case "btnToggleRowTotal": OnBtnToggleRowTotal(); break;
                case "btnTotalsTop": SetTotalsPos(true); break;
                case "btnTotalsBottom": SetTotalsPos(false); break;

                // Group 5: 注释
                case "btnSaveComments": SaveAllComments(); break;
                case "btnNewComment": OnBtnNewComment(); break;
                case "btnDelComment": OnBtnDeleteComment(); break;
                case "btnClearAllComments": ActionClearAllSheetComments(); break;
                case "btnToggleComments": OnBtnToggleComments(); break;

                // Group 6: 计划
                case "btnPlanSave": SavePlanningDataOnActiveSheet(); break;
                case "btnPlanRecalc": RecalculatePlanningOnActiveSheet(); break;
                case "btnPlanLock": OnBtnLockUnlockCell(); break;
                case "btnWsDraft": SetWorkStatusOnActiveSheet("Draft"); break;
                case "btnWsSubmitted": SetWorkStatusOnActiveSheet("Submitted"); break;
                case "btnWsApproved": SetWorkStatusOnActiveSheet("Approved"); break;
                case "btnPlanDisplayMode": EnablePlanningChangeMode(false); break;
                case "btnPlanEditMode": EnablePlanningChangeMode(true); break;
                case "btnPlanRollback": OnBtnPlanRollback(); break;
                case "btnPlanUnlockAll": ActionUnlockAllCells(); break;
                case "btnPlanPlus10": AdjustSelectedPlanningCellsByFactor(1.10); break;
                case "btnPlanMinus5": AdjustSelectedPlanningCellsByFactor(0.95); break;

                // Tab 2: 数棱设计
                case "btnDesDrill":
                case "btnGotoDetail": ActionDrillThrough(); break;
                case "btnGotoToc": GenerateWorkbookTocSheet(); break;
                case "btnDesFilterBlock": ActionToggleActiveFilterBanner(); break;
                case "btnDesSwitchMode": OnBtnToggleDetailMode(); break;
                case "btnThemeBlue": ActionSetTheme(ReportThemeStyle.ClassicBlue); break;
                case "btnThemeGreen": ActionSetTheme(ReportThemeStyle.EmeraldFinance); break;
                case "btnThemeGray":
                case "btnThemeAudit": ActionSetTheme(ReportThemeStyle.MinimalAudit); break;
                case "btnFreezeHeader": OnBtnFreezePanes(); break;
                case "btnUnfreezeHeader": ActionUnfreezePanes(); break;
                case "btnStaticSnapshot": OnBtnCreateStaticCopy(); break;
                case "btnStaticExport": ActionExportStandaloneWorkbook(); break;

                // Cross-Sheet Sync (Tab 1 & Tab 3)
                case "btnBroadcastFilters":
                case "btnCsSyncAll":
                    BroadcastActiveFiltersToAllSheets();
                    break;

                // Tab 3: 大岩AI
                case "btnAiAgentDialog": ActionOpenAiAgentWorkspace(); break;
                case "btnSqlStepDebug": ActionOpenSqlStepDebugger(""); break;
                case "btnAiConfigDirect":
                case "btnAiConfigLlm": AiOfficeAndCrossSheetEngine.ShowLlmConfigDialog(); break;
                case "btnAiGenCrossDemo": GenerateCrossSheetDemoWorkbook(); break;
                case "btnAiNlFormula": ActionShowAiFormulaDialog(); break;
                case "btnAiExplainFormula": ActionExplainActiveFormula(); break;
                case "btnAiDiagnoseErrors": ActionDiagnoseErrorsInteractive(); break;
                case "btnCsSmartLookup": ActionShowCrossSheetLookup(); break;
                case "btnCsMergeSheets": ActionShowMergeSheetsWizard(); break;
                case "btnCsReconcile": ActionShowReconcileWizard(); break;
                case "btnCsWorkbookToc": GenerateWorkbookTocSheet(); break;
            }
        }

        public string GetCoreHealthSummary()
        {
            return string.Format("OK|Addin=DataPrism.ExcelAddin|CoreInMemory=True|RibbonLoaded={0}|Datasets={1}",
                _ribbon != null, _datasets.Count);
        }

        #endregion

        #region Core State Helpers

        public SheetReportBinding GetActiveBinding()
        {
            if (_excelApp == null || _excelApp.ActiveSheet == null) return null;
            Excel.Worksheet ws = _excelApp.ActiveSheet as Excel.Worksheet;
            SheetReportBinding existing = GetBindingForWorksheet(ws);
            if (existing != null) return existing;
            return EnsureActiveSheetSyncedForTaskPane();
        }

        public SheetReportBinding EnsureActiveSheetSyncedForTaskPane()
        {
            if (_excelApp == null || _excelApp.Workbooks.Count == 0 || _excelApp.ActiveSheet == null) return null;
            Excel.Worksheet ws = _excelApp.ActiveSheet as Excel.Worksheet;
            if (ws == null) return null;

            SheetReportBinding existing = GetBindingForWorksheet(ws);
            if (existing != null && !existing.IsPassiveDetailBinding)
            {
                return existing;
            }

            WorkbookSession sess = GetSessionForWorkbook(ws.Parent as Excel.Workbook);
            string sig = ComputeQuickSheetSignature(ws);
            if (string.IsNullOrEmpty(sig))
            {
                if (existing != null && existing.IsPassiveDetailBinding)
                {
                    sess.BindingsBySheet.Remove(ws.Name);
                }
                return null;
            }

            if (existing != null && existing.IsPassiveDetailBinding && existing.PassiveSignature == sig && GetDataset(existing.DatasetId) != null)
            {
                return existing;
            }

            try
            {
                AnalysisDataset ds = DataProvidersAndGovernance.AnalyzeAndCleanExcelRange(
                    ws.UsedRange, ws.Name, new LocalExcelCleanConfig()
                );
                if (ds == null || ds.Columns.Count == 0 || ds.Rows.Count == 0)
                {
                    return null;
                }
                _datasets[ds.DatasetId] = ds;
                LayoutSnapshot passiveLay = BuildPassiveSheetLayout(ds);
                int initEndRow = 1;
                int initEndCol = 1;
                try
                {
                    Excel.Range ur = ws.UsedRange;
                    if (ur != null)
                    {
                        initEndRow = Math.Max(1, ur.Row + ur.Rows.Count - 1);
                        initEndCol = Math.Max(1, ur.Column + ur.Columns.Count - 1);
                    }
                }
                catch { }
                SheetReportBinding passiveBinding = new SheetReportBinding
                {
                    WorkbookSessionId = sess.Key,
                    SheetName = ws.Name,
                    SheetCodeName = SafeGetCodeName(ws),
                    DatasetId = ds.DatasetId,
                    InitialLayout = passiveLay.Clone(),
                    CurrentLayout = passiveLay,
                    IsPassiveDetailBinding = true,
                    PassiveSignature = sig,
                    LastStartRow = 1,
                    LastEndRow = initEndRow,
                    LastEndCol = initEndCol
                };
                sess.BindingsBySheet[ws.Name] = passiveBinding;
                return passiveBinding;
            }
            catch
            {
                return existing;
            }
        }

        private void RefreshAllTaskPanes()
        {
            for (int i = _taskPaneControls.Count - 1; i >= 0; i--)
            {
                DataPrismTaskPaneControl ctrl = _taskPaneControls[i];
                if (ctrl == null || ctrl.IsDisposed)
                {
                    _taskPaneControls.RemoveAt(i);
                    continue;
                }
                ctrl.RefreshFromBinding();
            }
        }

        public void ShowAndSyncTaskPaneForAnalysis()
        {
            try
            {
                if (_excelApp != null && _excelApp.ActiveSheet != null)
                {
                    Excel.Worksheet ws = _excelApp.ActiveSheet as Excel.Worksheet;
                    SheetReportBinding b = GetBindingForWorksheet(ws);
                    if (b != null && b.IsPassiveDetailBinding)
                    {
                        b.PassiveSignature = "";
                    }
                }
                EnsureActiveSheetSyncedForTaskPane();
                RequestHostShowTaskPane(0);
                RefreshAllTaskPanes();
                if (_ribbon != null) _ribbon.Invalidate();
            }
            catch { }
        }

        public void NotifyActiveSheetDataChanged()
        {
            try
            {
                if (_excelApp != null && _excelApp.ActiveSheet != null)
                {
                    Excel.Worksheet ws = _excelApp.ActiveSheet as Excel.Worksheet;
                    SheetReportBinding b = GetBindingForWorksheet(ws);
                    if (b != null && b.IsPassiveDetailBinding)
                    {
                        b.PassiveSignature = "";
                    }
                }
                EnsureActiveSheetSyncedForTaskPane();
                RefreshAllTaskPanes();
                if (_ribbon != null) _ribbon.Invalidate();
            }
            catch { }
        }

        public string GetTaskPaneFieldsSummary()
        {
            EnsureActiveSheetSyncedForTaskPane();
            if (_taskPaneControl != null)
            {
                _taskPaneControl.RefreshFromBinding();
                return _taskPaneControl.GetFieldsSummary();
            }
            SheetReportBinding b = EnsureActiveSheetSyncedForTaskPane();
            AnalysisDataset ds = b != null ? GetDataset(b.DatasetId) : null;
            if (b == null || ds == null) return "EMPTY";
            return string.Format("Passive={0}|Sheet={1}|Rows={2}|Cols={3}|Measures={4}|TotalCols={5}",
                b.IsPassiveDetailBinding,
                b.SheetName,
                string.Join(",", b.CurrentLayout.RowDimensions.ToArray()),
                string.Join(",", b.CurrentLayout.ColDimensions.ToArray()),
                b.CurrentLayout.Measures.Count,
                ds.Columns.Count);
        }

        private static string ComputeQuickSheetSignature(Excel.Worksheet ws)
        {
            if (ws == null) return "";
            try
            {
                Excel.Range used = ws.UsedRange;
                if (used == null) return "";
                int rCnt = used.Rows.Count;
                int cCnt = used.Columns.Count;
                if (rCnt < 2 || cCnt < 1) return "";

                int sampleCols = Math.Min(cCnt, 20);
                Excel.Range topRows = ws.Range[
                    ExcelSheetRenderer.ToA1(used.Row, used.Column),
                    ExcelSheetRenderer.ToA1(used.Row + Math.Min(rCnt - 1, 2), used.Column + sampleCols - 1)
                ];
                object raw = topRows.Value2;
                object[,] mat = raw as object[,];
                int nonBlank = 0;
                System.Text.StringBuilder hdrSb = new System.Text.StringBuilder();
                if (mat != null)
                {
                    int mr = mat.GetLength(0);
                    int mc = mat.GetLength(1);
                    for (int r = 1; r <= mr; r++)
                    {
                        for (int c = 1; c <= mc; c++)
                        {
                            string s = mat[r, c] != null ? Convert.ToString(mat[r, c]).Trim() : "";
                            if (s.Length > 0)
                            {
                                nonBlank++;
                                if (r == 1) hdrSb.Append(s).Append('|');
                            }
                        }
                    }
                }
                if (nonBlank < 2) return "";
                return string.Format("{0}:{1}x{2}:{3}", ws.Name, rCnt, cCnt, hdrSb.ToString());
            }
            catch
            {
                return "";
            }
        }

        private static LayoutSnapshot BuildPassiveSheetLayout(AnalysisDataset ds)
        {
            LayoutSnapshot snap = OlapAndPlanningEngine.BuildSmartInitialLayout(ds);
            snap.IsDetailMode = true;

            List<DataColumnDef> dims = new List<DataColumnDef>();
            List<DataColumnDef> measures = new List<DataColumnDef>();
            for (int i = 0; i < ds.Columns.Count; i++)
            {
                if (ds.Columns[i].Role == FieldSemanticRole.Dimension) dims.Add(ds.Columns[i]);
                else if (ds.Columns[i].Role == FieldSemanticRole.Measure) measures.Add(ds.Columns[i]);
            }

            // Populate up to 2 Row Dimensions + 1 Column Dimension + up to 4 Measures so all 4 TaskPane boxes immediately show meaningful fields!
            if (dims.Count >= 2 && snap.RowDimensions.Count == 1)
            {
                for (int i = 0; i < dims.Count; i++)
                {
                    string k = dims[i].Key;
                    if (!snap.RowDimensions.Contains(k) && !snap.ColDimensions.Contains(k))
                    {
                        snap.RowDimensions.Add(k);
                        break;
                    }
                }
            }
            if (snap.ColDimensions.Count == 0 && dims.Count >= 2)
            {
                for (int i = 0; i < dims.Count; i++)
                {
                    string k = dims[i].Key;
                    string nm = (dims[i].DisplayName + " " + k).ToLowerInvariant();
                    if (!snap.RowDimensions.Contains(k) &&
                        (nm.IndexOf("month") >= 0 || nm.IndexOf("date") >= 0 || nm.IndexOf("category") >= 0 || nm.IndexOf("product") >= 0 ||
                         nm.IndexOf("月") >= 0 || nm.IndexOf("期") >= 0 || nm.IndexOf("类") >= 0 || nm.IndexOf("产品") >= 0))
                    {
                        snap.ColDimensions.Add(k);
                        break;
                    }
                }
            }
            for (int m = 0; m < Math.Min(measures.Count, 4); m++)
            {
                string mk = measures[m].Key;
                bool exists = false;
                for (int j = 0; j < snap.Measures.Count; j++)
                {
                    if (string.Equals(snap.Measures[j].FieldKey, mk, StringComparison.OrdinalIgnoreCase)) { exists = true; break; }
                }
                if (!exists)
                {
                    snap.Measures.Add(new SelectedMeasureItem
                    {
                        FieldKey = mk,
                        Label = measures[m].DisplayName,
                        Aggregation = measures[m].IsPercent ? AggKind.AVG : AggKind.SUM
                    });
                }
            }
            return snap;
        }

        private SheetReportBinding GetBindingForWorksheet(Excel.Worksheet ws)
        {
            if (ws == null) return null;
            WorkbookSession sess = GetSessionForWorkbook(ws.Parent as Excel.Workbook);
            SheetReportBinding b;
            if (sess.BindingsBySheet.TryGetValue(ws.Name, out b) && b != null)
            {
                return b;
            }
            // Self-healing fallback ONLY within the same Workbook session when user renames a sheet tab!
            string codeName = SafeGetCodeName(ws);
            if (!string.IsNullOrEmpty(codeName))
            {
                string oldKey = null;
                foreach (KeyValuePair<string, SheetReportBinding> kv in sess.BindingsBySheet)
                {
                    if (kv.Value != null && string.Equals(kv.Value.SheetCodeName, codeName, StringComparison.OrdinalIgnoreCase))
                    {
                        oldKey = kv.Key;
                        b = kv.Value;
                        break;
                    }
                }
                if (b != null && oldKey != null)
                {
                    sess.BindingsBySheet.Remove(oldKey);
                    b.SheetName = ws.Name;
                    sess.BindingsBySheet[ws.Name] = b;
                    Log("INFO", "跨表重命名自愈", string.Format("检测到工作表由 [{0}] 重命名为 [{1}]，已自动迁移多维模型绑定。", oldKey, ws.Name));
                    return b;
                }
            }
            return null;
        }

        private static string SafeGetCodeName(Excel.Worksheet ws)
        {
            if (ws == null) return "";
            try { return ws.CodeName ?? ""; } catch { return ""; }
        }

        public AnalysisDataset GetDataset(string datasetId)
        {
            if (string.IsNullOrEmpty(datasetId)) return null;
            AnalysisDataset ds;
            _datasets.TryGetValue(datasetId, out ds);
            return ds;
        }

        private Excel.Worksheet EnsureActiveWorkbookAndSheet()
        {
            if (_excelApp.Workbooks.Count == 0)
            {
                _excelApp.Workbooks.Add(Type.Missing);
            }
            return (Excel.Worksheet)_excelApp.ActiveSheet;
        }

        private void RequestHostShowTaskPane()
        {
            RequestHostShowTaskPane(0);
        }

        private void RequestHostShowTaskPane(int tabIndex)
        {
            try
            {
                if (_excelApp == null) return;
                object idx = "DataPrism.ExcelAddin";
                COMAddIn addin = _excelApp.COMAddIns.Item(ref idx);
                IDataPrismAutomation auto = addin != null ? addin.Object as IDataPrismAutomation : null;
                if (auto != null) auto.ShowTaskPaneTab(tabIndex);
            }
            catch { }
        }

        public bool GetFieldDescriptionsEnabled()
        {
            return FieldLogicExplainer.FieldDescriptionsEnabled;
        }

        public void SetFieldDescriptionsEnabled(bool enabled)
        {
            FieldLogicExplainer.FieldDescriptionsEnabled = enabled;
            PersistenceStore.SaveFieldDescEnabled(enabled);

            for (int i = _taskPaneControls.Count - 1; i >= 0; i--)
            {
                DataPrismTaskPaneControl ctrl = _taskPaneControls[i];
                if (ctrl == null || ctrl.IsDisposed)
                {
                    _taskPaneControls.RemoveAt(i);
                    continue;
                }
                ctrl.ApplyFieldDescriptionsVisibility(enabled);
                if (enabled) ctrl.RefreshFromBinding();
            }

            if (_excelApp != null)
            {
                try
                {
                    foreach (Excel.Workbook wb in _excelApp.Workbooks)
                    {
                        foreach (Excel.Worksheet ws in wb.Worksheets)
                        {
                            SheetReportBinding b = GetBindingForWorksheet(ws);
                            if (!enabled)
                            {
                                StripSystemFieldCommentsFromSheet(ws, b);
                            }
                            else
                            {
                                if (b != null && !b.IsPassiveDetailBinding)
                                {
                                    RefreshBindingIfAllowed(ws, b, true);
                                }
                                else
                                {
                                    RestorePassiveFieldCommentsOnSheet(ws, b);
                                }
                            }
                        }
                    }
                }
                catch { }
            }

            if (_ribbon != null) _ribbon.Invalidate();
            Log("INFO", "字段描述开关", enabled ? "已开启字段取值逻辑与 SQL 说明显示。" : "已关闭全部字段描述（右侧悬停弹窗、底部预览与表头提示均已隐藏）。");
        }

        private static bool IsSystemFieldCommentText(string txt)
        {
            if (string.IsNullOrEmpty(txt)) return false;
            string trim = txt.TrimStart();
            if (trim.StartsWith("数棱智析 · 字段取值逻辑") || trim.StartsWith("【字段】") ||
                trim.StartsWith("【来源表") || trim.StartsWith("【执行SQL】"))
            {
                return true;
            }
            if (trim.IndexOf("【执行SQL】") >= 0 || trim.IndexOf("【等价SQL】") >= 0 || trim.IndexOf("【Excel公式】") >= 0)
            {
                return true;
            }
            bool hasFieldTag = trim.IndexOf("【字段】") >= 0;
            if (hasFieldTag && (trim.IndexOf("【SQL】") >= 0 || trim.IndexOf("【公式") >= 0 ||
                trim.IndexOf("【来源】") >= 0 || trim.IndexOf("【逻辑说明】") >= 0 || trim.IndexOf("【命中记录】") >= 0))
            {
                return true;
            }
            return false;
        }

        private static void StripSystemFieldCommentsFromSheet(Excel.Worksheet ws, SheetReportBinding b)
        {
            if (ws == null) return;
            try
            {
                Excel.Comments cmts = ws.Comments;
                if (cmts == null || cmts.Count == 0) return;
                for (int i = cmts.Count; i >= 1; i--)
                {
                    try
                    {
                        Excel.Comment c = cmts.Item(i);
                        if (c == null) continue;
                        string parentA1 = "";
                        try
                        {
                            Excel.Range pr = c.Parent as Excel.Range;
                            if (pr != null) parentA1 = ExcelSheetRenderer.ToA1(pr.Row, pr.Column);
                        }
                        catch { }
                        string txt = c.Text(Type.Missing, Type.Missing, Type.Missing) ?? "";
                        bool isTracked = b != null && !b.IsPassiveDetailBinding && parentA1.Length > 0 && b.SystemLogicCommentCells.Contains(parentA1);
                        if (isTracked || IsSystemFieldCommentText(txt))
                        {
                            c.Delete();
                        }
                    }
                    catch { }
                }
            }
            catch { }
        }

        private void RestorePassiveFieldCommentsOnSheet(Excel.Worksheet ws, SheetReportBinding existingBinding)
        {
            if (ws == null) return;
            try
            {
                Excel.Range used = ws.UsedRange;
                if (used == null || used.Rows.Count < 2 || used.Columns.Count < 1) return;

                AnalysisDataset ds = existingBinding != null ? GetDataset(existingBinding.DatasetId) : null;
                if (ds == null)
                {
                    ds = DataProvidersAndGovernance.AnalyzeAndCleanExcelRange(used, ws.Name, new LocalExcelCleanConfig());
                    if (ds != null && ds.Columns.Count > 0) _datasets[ds.DatasetId] = ds;
                }
                if (ds == null || ds.Columns.Count == 0) return;

                int startR = used.Row;
                int startC = used.Column;
                int maxCols = Math.Min(used.Columns.Count, 80);
                for (int c = 0; c < maxCols; c++)
                {
                    Excel.Range hdrCell = (Excel.Range)ws.Cells[startR, startC + c];
                    string hdrText = Convert.ToString(hdrCell.Value2 ?? "").Trim();
                    if (string.IsNullOrEmpty(hdrText)) continue;

                    Excel.Comment existingCmt = null;
                    try { existingCmt = hdrCell.Comment; } catch { }
                    if (existingCmt != null)
                    {
                        string existingTxt = "";
                        try { existingTxt = existingCmt.Text(Type.Missing, Type.Missing, Type.Missing) ?? ""; } catch { }
                        if (!IsSystemFieldCommentText(existingTxt)) continue; // Preserve user-written comments!
                    }

                    DataColumnDef matched = ds.FindColumn(hdrText);
                    if (matched == null)
                    {
                        matched = new DataColumnDef
                        {
                            Key = hdrText,
                            DisplayName = hdrText,
                            Role = FieldSemanticRole.Dimension,
                            SourceTableOrFile = ws.Name,
                            SourceColumnName = hdrText
                        };
                    }
                    SelectedMeasureItem mi = matched.Role == FieldSemanticRole.Measure
                        ? new SelectedMeasureItem { FieldKey = matched.Key, Label = matched.DisplayName, Aggregation = matched.IsPercent ? AggKind.AVG : AggKind.SUM }
                        : null;
                    string tip = FieldLogicExplainer.BuildHoverExplanation(ds, existingBinding, matched, mi, null);
                    if (!string.IsNullOrEmpty(tip))
                    {
                        AiOfficeAndCrossSheetEngine.AttachHoverLogicComment(hdrCell, tip);
                    }
                }
            }
            catch { }
        }

        private void BindDatasetToSheet(Excel.Worksheet ws, AnalysisDataset ds)
        {
            WorkbookSession sess = GetSessionForWorkbook(ws.Parent as Excel.Workbook);
            _datasets[ds.DatasetId] = ds;
            LayoutSnapshot initLayout = OlapAndPlanningEngine.BuildSmartInitialLayout(ds);
            SheetReportBinding b = new SheetReportBinding
            {
                WorkbookSessionId = sess.Key,
                SheetName = ws.Name,
                SheetCodeName = SafeGetCodeName(ws),
                DatasetId = ds.DatasetId,
                InitialLayout = initLayout.Clone(),
                CurrentLayout = initLayout,
                SavedPlanningDeltaBySemanticKey = PersistenceStore.LoadSavedPlanningDeltas(ds.DatasetId)
            };
            sess.BindingsBySheet[ws.Name] = b;
            RefreshBindingIfAllowed(ws, b, true);
            RequestHostShowTaskPane(0);
        }

        private void ReloadDatasetFromOriginSheetIfPresent(Excel.Workbook wb, AnalysisDataset ds, string targetReportSheetName)
        {
            if (ds == null) return;
            if (string.Equals(ds.SourceType, "SQLITE", StringComparison.OrdinalIgnoreCase) &&
                !string.IsNullOrEmpty(ds.SourceFilePath) && !string.IsNullOrEmpty(ds.SqliteTableName))
            {
                try
                {
                    AnalysisDataset freshSq = DataProvidersAndGovernance.LoadSqliteTable(ds.SourceFilePath, ds.SqliteTableName);
                    if (freshSq != null && freshSq.Columns.Count > 0)
                    {
                        ds.Rows = freshSq.Rows;
                        ds.GovernanceLogs = freshSq.GovernanceLogs;
                        ds.LoadedAt = DateTime.Now;
                    }
                }
                catch { }
                return;
            }
            if (!string.IsNullOrEmpty(ds.SourceFilePath) && File.Exists(ds.SourceFilePath) &&
                string.IsNullOrEmpty(ds.OriginSourceSheetName) &&
                !string.Equals(ds.SourceType, "MYSQL", StringComparison.OrdinalIgnoreCase))
            {
                try
                {
                    AnalysisDataset freshExt = DataProvidersAndGovernance.ImportExternalTableFile(_excelApp, ds.SourceFilePath, ds.SourceSheetName, new LocalExcelCleanConfig());
                    if (freshExt != null && freshExt.Rows.Count > 0)
                    {
                        ds.Rows = freshExt.Rows;
                        ds.GovernanceLogs = freshExt.GovernanceLogs;
                        ds.LoadedAt = DateTime.Now;
                    }
                }
                catch { }
                return;
            }
            if (string.Equals(ds.SourceType, "MYSQL", StringComparison.OrdinalIgnoreCase) &&
                !string.IsNullOrEmpty(ds.MysqlDatabase) && !string.IsNullOrEmpty(ds.MysqlObjectName))
            {
                try
                {
                    AnalysisDataset freshMysql = DataProvidersAndGovernance.LoadMysqlObjectViaGateway(ds.MysqlDatabase, ds.MysqlObjectName);
                    if (freshMysql != null && freshMysql.Columns.Count > 0)
                    {
                        ds.Rows = freshMysql.Rows;
                        ds.GovernanceLogs = freshMysql.GovernanceLogs;
                        ds.LoadedAt = DateTime.Now;
                    }
                }
                catch { }
                return;
            }
            if (wb == null || string.IsNullOrEmpty(ds.OriginSourceSheetName)) return;
            if (string.Equals(ds.OriginSourceSheetName, targetReportSheetName, StringComparison.OrdinalIgnoreCase)) return;

            Excel.Worksheet originWs = AiOfficeAndCrossSheetEngine.FindSheet(wb, ds.OriginSourceSheetName);
            if (originWs == null || originWs.UsedRange == null || originWs.UsedRange.Rows.Count < 2) return;

            try
            {
                AnalysisDataset fresh = DataProvidersAndGovernance.AnalyzeAndCleanExcelRange(
                    originWs.UsedRange, originWs.Name, new LocalExcelCleanConfig()
                );
                if (fresh != null && fresh.Rows.Count > 0)
                {
                    // Re-map column keys by DisplayName so user's current row/col/measure layout stays intact!
                    List<Dictionary<string, object>> remappedRows = new List<Dictionary<string, object>>(fresh.Rows.Count);
                    Dictionary<string, string> freshKeyToOldKey = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                    for (int i = 0; i < fresh.Columns.Count; i++)
                    {
                        DataColumnDef fc = fresh.Columns[i];
                        string mappedKey = fc.Key;
                        for (int j = 0; j < ds.Columns.Count; j++)
                        {
                            if (string.Equals(ds.Columns[j].DisplayName, fc.DisplayName, StringComparison.OrdinalIgnoreCase))
                            {
                                mappedKey = ds.Columns[j].Key;
                                break;
                            }
                        }
                        freshKeyToOldKey[fc.Key] = mappedKey;
                    }
                    for (int r = 0; r < fresh.Rows.Count; r++)
                    {
                        Dictionary<string, object> nr = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
                        foreach (KeyValuePair<string, object> kv in fresh.Rows[r])
                        {
                            string targetKey;
                            if (!freshKeyToOldKey.TryGetValue(kv.Key, out targetKey)) targetKey = kv.Key;
                            nr[targetKey] = kv.Value;
                        }
                        remappedRows.Add(nr);
                    }
                    ds.Rows = remappedRows;
                    ds.GovernanceLogs = fresh.GovernanceLogs;
                }
            }
            catch { }
        }

        private void RefreshBindingIfAllowed(Excel.Worksheet ws, SheetReportBinding b, bool forceIgnorePause)
        {
            if (ws == null || b == null) return;
            AnalysisDataset ds = GetDataset(b.DatasetId);
            if (ds == null) return;

            if (b.IsPassiveDetailBinding)
            {
                if (b.InitialPassiveEndRow <= 0) b.InitialPassiveEndRow = b.LastEndRow;
                if (b.InitialPassiveEndCol <= 0) b.InitialPassiveEndCol = b.LastEndCol;
            }
            b.IsPassiveDetailBinding = false;
            if (!b.PauseRefresh || forceIgnorePause)
            {
                _isRenderingGrid++;
                try
                {
                    ComputedGridResult computed = OlapAndPlanningEngine.ComputeGrid(ds, b);
                    ExcelSheetRenderer.RenderGridToWorksheet(ws, computed, b, _commentsMap);
                }
                finally { _isRenderingGrid--; }
            }
            RefreshAllTaskPanes();
            if (_ribbon != null) _ribbon.Invalidate();
        }

        private CellSemanticMeta GetSelectedCellMeta(SheetReportBinding b)
        {
            if (_excelApp == null || b == null) return null;
            Excel.Range sel = _excelApp.Selection as Excel.Range;
            if (sel == null) return null;
            Excel.Range firstCell = (Excel.Range)sel.Cells[1, 1];
            string a1 = ExcelSheetRenderer.ToA1(firstCell.Row, firstCell.Column);
            CellSemanticMeta meta;
            b.RenderedCellsByA1.TryGetValue(a1, out meta);
            return meta;
        }

        private void Log(string level, string category, string msg)
        {
            _logs.Add(new SystemLogMessage
            {
                Timestamp = DateTime.Now,
                Level = level,
                Category = category,
                Message = msg
            });
            try
            {
                if (_excelApp != null)
                {
                    _excelApp.StatusBar = "【数棱智析】" + msg;
                }
            }
            catch { }
        }

        private void OnExcelSheetActivate(object sh)
        {
            EnsureActiveSheetSyncedForTaskPane();
            RefreshAllTaskPanes();
            if (_ribbon != null) _ribbon.Invalidate();
        }

        private void OnExcelSheetChange(object sh, Excel.Range target)
        {
            if (_isRenderingGrid > 0 || _undoCaptureDepth > 0) return;
            try
            {
                Excel.Worksheet ws = sh as Excel.Worksheet;
                if (ws == null) return;
                SheetReportBinding b = GetBindingForWorksheet(ws);
                if (b == null || b.IsPassiveDetailBinding)
                {
                    if (b != null) b.PassiveSignature = "";
                    EnsureActiveSheetSyncedForTaskPane();
                    RefreshAllTaskPanes();
                }
            }
            catch { }
        }

        private void OnExcelSheetSelectionChange(object sh, Excel.Range target)
        {
            try
            {
                if (!FieldLogicExplainer.FieldDescriptionsEnabled) return;
                if (_taskPaneControl == null || target == null) return;
                EnsureActiveSheetSyncedForTaskPane();
                Excel.Range firstCell = (Excel.Range)target.Cells[1, 1];
                string a1 = ExcelSheetRenderer.ToA1(firstCell.Row, firstCell.Column);
                string tip = GetCellHoverTooltipText(a1);
                if (!string.IsNullOrEmpty(tip) && !tip.StartsWith("NO_"))
                {
                    for (int i = 0; i < _taskPaneControls.Count; i++)
                    {
                        if (_taskPaneControls[i] != null && !_taskPaneControls[i].IsDisposed)
                            _taskPaneControls[i].UpdateHoverLogicText(tip);
                    }
                }
            }
            catch { }
        }

        public string GetFieldHoverExplanation(string fieldKey, bool isMeasure)
        {
            if (!FieldLogicExplainer.FieldDescriptionsEnabled) return "";
            SheetReportBinding b = EnsureActiveSheetSyncedForTaskPane();
            if (b == null) return "";
            AnalysisDataset ds = GetDataset(b.DatasetId);
            if (ds == null) return "";

            DataColumnDef col = ds.FindColumn(fieldKey);
            string resolvedKey = col != null ? col.Key : fieldKey;
            SelectedMeasureItem mi = null;
            if (b.CurrentLayout != null && b.CurrentLayout.Measures != null)
            {
                for (int i = 0; i < b.CurrentLayout.Measures.Count; i++)
                {
                    if (string.Equals(b.CurrentLayout.Measures[i].FieldKey, resolvedKey, StringComparison.OrdinalIgnoreCase))
                    {
                        mi = b.CurrentLayout.Measures[i];
                        break;
                    }
                }
            }
            if (mi == null && isMeasure && col != null)
            {
                mi = new SelectedMeasureItem { FieldKey = col.Key, Label = col.DisplayName, Aggregation = col.IsPercent ? AggKind.AVG : AggKind.SUM };
            }
            return FieldLogicExplainer.BuildHoverExplanation(ds, b, col, mi, null);
        }

        public string GetCellHoverTooltipText(string addressA1)
        {
            if (!FieldLogicExplainer.FieldDescriptionsEnabled) return "";
            SheetReportBinding b = EnsureActiveSheetSyncedForTaskPane();
            if (b == null) return "NO_BINDING";
            AnalysisDataset ds = GetDataset(b.DatasetId);
            if (ds == null) return "NO_DS";

            CellSemanticMeta meta;
            if (!b.RenderedCellsByA1.TryGetValue(addressA1, out meta) || meta == null)
            {
                if (_excelApp != null && _excelApp.ActiveSheet != null)
                {
                    try
                    {
                        Excel.Worksheet ws = (Excel.Worksheet)_excelApp.ActiveSheet;
                        Excel.Range targetCell = ws.Range[addressA1];
                        Excel.Comment c = targetCell.Comment;
                        if (c != null) return c.Text(Type.Missing, Type.Missing, Type.Missing);

                        // On raw/passive detail sheets, clicking ANY cell in column C (e.g. D6) looks up column header (D1) comment + field explanation!
                        int colIdx = targetCell.Column;
                        Excel.Comment hdrCmt = ((Excel.Range)ws.Cells[1, colIdx]).Comment;
                        string hdrName = Convert.ToString(((Excel.Range)ws.Cells[1, colIdx]).Value2 ?? "").Trim();
                        string cellVal = Convert.ToString(targetCell.Value2 ?? "");
                        DataColumnDef matchedCol = null;
                        for (int i = 0; i < ds.Columns.Count; i++)
                        {
                            if (string.Equals(ds.Columns[i].DisplayName, hdrName, StringComparison.OrdinalIgnoreCase) ||
                                string.Equals(ds.Columns[i].SourceColumnName, hdrName, StringComparison.OrdinalIgnoreCase))
                            {
                                matchedCol = ds.Columns[i];
                                break;
                            }
                        }
                        if (hdrCmt != null)
                        {
                            string baseSql = hdrCmt.Text(Type.Missing, Type.Missing, Type.Missing);
                            return !string.IsNullOrEmpty(cellVal)
                                ? (baseSql + "\r\n【当前选中单元格 " + addressA1 + " 取值】" + cellVal)
                                : baseSql;
                        }
                        if (matchedCol != null)
                        {
                            bool isM = matchedCol.Role == FieldSemanticRole.Measure;
                            return GetFieldHoverExplanation(matchedCol.Key, isM);
                        }
                    }
                    catch { }
                }
                return "";
            }

            DataColumnDef col = !string.IsNullOrEmpty(meta.DimensionKey)
                ? ds.FindColumn(meta.DimensionKey)
                : (!string.IsNullOrEmpty(meta.MeasureKey) ? ds.FindColumn(meta.MeasureKey) : null);

            SelectedMeasureItem mi = null;
            if (!string.IsNullOrEmpty(meta.MeasureKey) && b.CurrentLayout != null)
            {
                for (int i = 0; i < b.CurrentLayout.Measures.Count; i++)
                {
                    if (string.Equals(b.CurrentLayout.Measures[i].FieldKey, meta.MeasureKey, StringComparison.OrdinalIgnoreCase))
                    {
                        mi = b.CurrentLayout.Measures[i];
                        break;
                    }
                }
            }
            return FieldLogicExplainer.BuildHoverExplanation(ds, b, col, mi, meta);
        }

        #endregion

        #region Right-Click Cell Context Menu inside Native Excel

        private void OnExcelSheetBeforeRightClick(object sh, Excel.Range target, ref bool cancel)
        {
            try
            {
                RemoveCustomContextMenu();
                Excel.Worksheet ws = sh as Excel.Worksheet;
                if (ws == null) return;
                SheetReportBinding b = GetBindingForWorksheet(ws);
                if (b == null) return;

                CommandBar cellBar = _excelApp.CommandBars["Cell"];
                if (cellBar == null) return;

                CommandBarPopup popup = (CommandBarPopup)cellBar.Controls.Add(MsoControlType.msoControlPopup, Type.Missing, Type.Missing, 1, true);
                popup.Caption = "数棱智析 · 多维分析与回退 (DataPrism)";
                popup.Tag = "DataPrism_CtxMenu";

                AnalysisDataset ds = GetDataset(b.DatasetId);
                LayoutSnapshot lay = b.CurrentLayout;
                CellSemanticMeta meta = null;
                if (target != null)
                {
                    Excel.Range first = (Excel.Range)target.Cells[1, 1];
                    b.RenderedCellsByA1.TryGetValue(ExcelSheetRenderer.ToA1(first.Row, first.Column), out meta);
                }

                // 1. Universal Undo / Redo / Reset to Start
                AddCtxButton(popup, "刷新当前报表", false, delegate { ActionRefreshActive(); });
                if (_undoMgr.UndoCount > 0)
                {
                    AddCtxButton(popup, "↶ 回退上一步 (" + _undoMgr.PeekUndoTitle() + ")", true, delegate { UndoActiveReport(); });
                }
                if (_undoMgr.RedoCount > 0)
                {
                    AddCtxButton(popup, "↷ 重做下一步", _undoMgr.UndoCount == 0, delegate { RedoActiveReport(); });
                }
                AddCtxButton(popup, "↺ 恢复初始默认状态", (_undoMgr.UndoCount == 0 && _undoMgr.RedoCount == 0), delegate { BackToInitialState(); });

                // 2. Member Filtering & Symmetric Filter Removal
                AddCtxButton(popup, "仅保留当前成员·留驻行列轴", true, delegate { ActionKeepSelectedMember(false); });
                AddCtxButton(popup, "按当前成员背景切片·移出轴并展开下级", false, delegate { ActionKeepSelectedMember(true); });
                AddCtxButton(popup, "排除当前选中成员", false, delegate { ActionExcludeSelectedMember(); });
                AddCtxButton(popup, "按成员列表勾选过滤...", false, delegate { OnBtnFilterByMember(); });

                bool hasAnyFilter = lay.AllowedMembersByField.Count > 0 || lay.ExcludedMembersByField.Count > 0 || lay.MeasureFilter != null;
                if (meta != null && !string.IsNullOrEmpty(meta.DimensionKey) &&
                    (lay.AllowedMembersByField.ContainsKey(meta.DimensionKey) || lay.ExcludedMembersByField.ContainsKey(meta.DimensionKey)))
                {
                    DataColumnDef fCol = ds != null ? ds.FindColumn(meta.DimensionKey) : null;
                    string dKey = meta.DimensionKey;
                    AddCtxButton(popup, "↺ 取消维度【" + (fCol != null ? fCol.DisplayName : dKey) + "】的过滤", false, delegate { ActionClearFieldFilter(dKey); });
                }
                else
                {
                    AddCtxButton(popup, "↺ 取消当前选中维度过滤", false, delegate { ActionClearSelectedDimensionFilter(); });
                }
                if (hasAnyFilter)
                {
                    AddCtxButton(popup, "↺ 清除全部成员过滤与度量条件", false, delegate { ClearAllFiltersAndConditions(); });
                }

                // 3. Drilldown Submenu (Drilldown Downward / Across / Remove Drilldown / Swap Axes)
                CommandBarPopup subDrill = (CommandBarPopup)popup.Controls.Add(MsoControlType.msoControlPopup, Type.Missing, Type.Missing, Type.Missing, true);
                subDrill.Caption = "下钻与切换维度";
                subDrill.BeginGroup = true;
                AddCtxButton(subDrill, "向下展开下一级层次维度", false, delegate { ExpandHierarchyActiveReport(); });
                AddCtxButton(subDrill, "↺ 向上折叠收起末级维度", false, delegate { CollapseHierarchyActiveReport(); });
                AddCtxButton(subDrill, "↺ 移除当前选中维度下钻", false, delegate { ActionRemoveSelectedDrilldown(); });
                AddCtxButton(subDrill, "交换行与列维度", true, delegate { SwapAxesActiveReport(); });
                if (ds != null)
                {
                    bool firstFree = true;
                    for (int i = 0; i < ds.Columns.Count; i++)
                    {
                        DataColumnDef cd = ds.Columns[i];
                        if (cd.Role != FieldSemanticRole.Dimension) continue;
                        if (lay.RowDimensions.Contains(cd.Key) || lay.ColDimensions.Contains(cd.Key)) continue;
                        string freeKey = cd.Key;
                        string freeName = cd.DisplayName;
                        AddCtxButton(subDrill, "按【" + freeName + "】向下钻取行", firstFree, delegate { ActionMoveField(freeKey, "ROW"); });
                        firstFree = false;
                        AddCtxButton(subDrill, "按【" + freeName + "】横向展开列", false, delegate { ActionMoveField(freeKey, "COL"); });
                    }
                }

                // 4. Conditions, Alert Thresholds & Zero Suppression Submenu (with Cancel on each!)
                CommandBarPopup subCond = (CommandBarPopup)popup.Controls.Add(MsoControlType.msoControlPopup, Type.Missing, Type.Missing, Type.Missing, true);
                subCond.Caption = "排名条件、红绿灯预警与零值抑制";
                AddCtxButton(subCond, "排名条件：仅显示 Top 5 头部成员", false, delegate { ApplyConditionTopN(5, false); });
                AddCtxButton(subCond, "排名条件：仅显示 Bottom 5 末位成员", false, delegate { ApplyConditionTopN(5, true); });
                AddCtxButton(subCond, "↺ 停用/取消度量条件过滤", false, delegate { ActionClearMeasureCondition(); });
                AddCtxButton(subCond, "红绿灯预警：设置好/中/差阈值...", true, delegate { ActionOpenAlertThresholdDialog(); });
                AddCtxButton(subCond, "↺ 停用/清除红绿灯预警高亮", false, delegate { ApplyAlertRule(0, 0, false); });
                AddCtxButton(subCond, "零值抑制：隐藏全零数据行", true, delegate { SetZeroSuppression("ROWS"); });
                AddCtxButton(subCond, "零值抑制：隐藏全零行与全零列", false, delegate { SetZeroSuppression("ROWS_AND_COLS"); });
                AddCtxButton(subCond, "↺ 取消零值抑制：显示全部零值", false, delegate { SetZeroSuppression("NONE"); });

                // 5. Sort & Cancel Sort
                AddCtxButton(popup, "按此列降序排序 (Z → A)", true, delegate { ActionSort(false); });
                AddCtxButton(popup, "按此列升序排序 (A → Z)", false, delegate { ActionSort(true); });
                if (!string.IsNullOrEmpty(lay.SortTargetKey))
                {
                    AddCtxButton(popup, "↺ 取消排序：恢复默认成员顺序", false, delegate { ActionClearSort(); });
                }

                // 6. Report Jump & Drill-Through
                CommandBarPopup subGoto = (CommandBarPopup)popup.Controls.Add(MsoControlType.msoControlPopup, Type.Missing, Type.Missing, Type.Missing, true);
                subGoto.Caption = "穿透与关联报表跳转";
                subGoto.BeginGroup = true;
                AddCtxButton(subGoto, "穿透生成底层明细账页", false, delegate { ActionDrillThrough(); });
                AddCtxButton(subGoto, "跳转全工作簿目录总览页", false, delegate { GenerateWorkbookTocSheet(); });

                // 7. Comments, Lock/Unlock & Report Properties
                AddCtxButton(popup, "新建/编辑语义批注...", true, delegate { OnBtnNewComment(); });
                AddCtxButton(popup, "↺ 删除当前单元格批注", false, delegate { OnBtnDeleteComment(); });
                AddCtxButton(popup, "锁定/解锁计划单元格", true, delegate { OnBtnLockUnlockCell(); });
                if (b.LockedSemanticKeys.Count > 0)
                {
                    AddCtxButton(popup, "↺ 一键解锁全部锁定单元格", false, delegate { ActionUnlockAllCells(); });
                }
                AddCtxButton(popup, "查看报表与数据源属性...", true, delegate { OnBtnShowQueryProperties(); });
                AddCtxButton(popup, "打开右侧多维设计面板", false, delegate { RequestHostShowTaskPane(); });
            }
            catch { }
        }

        private void AddCtxButton(CommandBarPopup parent, string caption, bool beginGroup, _CommandBarButtonEvents_ClickEventHandler handler)
        {
            CommandBarButton btn = (CommandBarButton)parent.Controls.Add(MsoControlType.msoControlButton, Type.Missing, Type.Missing, Type.Missing, true);
            btn.Caption = caption;
            btn.BeginGroup = beginGroup;
            btn.Click += handler;
            _ctxButtons.Add(btn);
        }

        private void RemoveCustomContextMenu()
        {
            _ctxButtons.Clear();
            if (_excelApp == null) return;
            try
            {
                CommandBar cellBar = _excelApp.CommandBars["Cell"];
                for (int i = cellBar.Controls.Count; i >= 1; i--)
                {
                    CommandBarControl ctrl = cellBar.Controls[i];
                    if (ctrl != null && ctrl.Tag == "DataPrism_CtxMenu")
                    {
                        ctrl.Delete(false);
                    }
                }
            }
            catch { }
        }

        #endregion

        #region Ribbon & TaskPane Action Implementations

        public void ActionInsertBuiltinModel()
        {
            InsertBuiltinSalesBudgetReport();
        }

        public void ActionOpenLocalGovernanceWizard()
        {
            try
            {
                Excel.Worksheet activeWs = EnsureActiveWorkbookAndSheet();
                Excel.Range used = activeWs.UsedRange;
                if (used == null || used.Rows.Count < 2)
                {
                    OnBtnImportCsvFile();
                    return;
                }
                AnalysisDataset cleaned = DataProvidersAndGovernance.AnalyzeAndCleanExcelRange(
                    used, activeWs.Name, new LocalExcelCleanConfig()
                );
                RecordUndoSnapshot("治理本地工作表", false);
                Excel.Workbook wb = (Excel.Workbook)activeWs.Parent;
                Excel.Worksheet outWs = FindOrCreateAnalysisSheet(wb, "数棱分析_" + TruncateName(activeWs.Name, 14));
                ((Excel._Worksheet)outWs).Activate();
                BindDatasetToSheet(outWs, cleaned);
                Log("SUCCESS", "本地Excel治理", string.Join("；", cleaned.GovernanceLogs.ToArray()));
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "本地 Excel 格式清洗提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private void OnBtnImportCsvFile()
        {
            using (OpenFileDialog ofd = new OpenFileDialog())
            {
                ofd.Title = "选择要导入分析的 CSV / Excel 台账 / SQLite 数据库";
                ofd.InitialDirectory = Environment.GetFolderPath(Environment.SpecialFolder.Desktop);
                ofd.Filter = "CSV/TSV 平面文件 (*.csv;*.tsv;*.txt)|*.csv;*.tsv;*.txt|Excel 工作簿 (*.xlsx;*.xls;*.xlsm)|*.xlsx;*.xls;*.xlsm|SQLite 数据库 (*.sqlite;*.sqlite3;*.db)|*.sqlite;*.sqlite3;*.db|所有支持文件 (*.csv;*.tsv;*.txt;*.xlsx;*.xls;*.sqlite;*.sqlite3;*.db)|*.csv;*.tsv;*.txt;*.xlsx;*.xls;*.sqlite;*.sqlite3;*.db|所有文件 (*.*)|*.*";
                if (ofd.ShowDialog() == DialogResult.OK)
                {
                    try
                    {
                        string ext = (Path.GetExtension(ofd.FileName) ?? "").ToLowerInvariant();
                        string pickedTarget = null;
                        if (ext == ".sqlite" || ext == ".sqlite3" || ext == ".db")
                        {
                            List<string> tbls = DataProvidersAndGovernance.ListSqliteTables(ofd.FileName);
                            if (tbls.Count > 1)
                            {
                                string selTbl;
                                if (!NativeDialogs.ShowPickWorksheetDialog(tbls, tbls[0], out selTbl)) return;
                                pickedTarget = selTbl;
                            }
                            else if (tbls.Count == 1) pickedTarget = tbls[0];
                        }
                        else if (ext == ".xlsx" || ext == ".xls" || ext == ".xlsm")
                        {
                            List<string> shNames = DataProvidersAndGovernance.ListExcelFileSheets(_excelApp, ofd.FileName);
                            if (shNames.Count > 1)
                            {
                                string selSh;
                                if (!NativeDialogs.ShowPickWorksheetDialog(shNames, shNames[0], out selSh)) return;
                                pickedTarget = selSh;
                            }
                            else if (shNames.Count == 1) pickedTarget = shNames[0];
                        }
                        ImportExternalFileToReportWithSelection(ofd.FileName, pickedTarget);
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show(ex.Message, "导入失败", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
            }
        }

        public string ImportExternalFileToReport(string filePath)
        {
            return ImportExternalFileToReportWithSelection(filePath, null);
        }

        public string ImportExternalFileToReportWithSelection(string filePath, string sheetOrTableName)
        {
            AnalysisDataset ds = DataProvidersAndGovernance.ImportExternalTableFile(_excelApp, filePath, sheetOrTableName, new LocalExcelCleanConfig());
            Excel.Worksheet baseWs = EnsureActiveWorkbookAndSheet();
            RecordUndoSnapshot("导入外部文件", false);
            Excel.Workbook wb = (Excel.Workbook)baseWs.Parent;
            string suffix = !string.IsNullOrEmpty(sheetOrTableName) ? ("_" + sheetOrTableName) : "";
            string shortBase = TruncateName(Path.GetFileNameWithoutExtension(filePath) + suffix, 14);
            Excel.Worksheet outWs = FindOrCreateAnalysisSheet(wb, "数棱_" + shortBase);
            ((Excel._Worksheet)outWs).Activate();
            BindDatasetToSheet(outWs, ds);
            Log("SUCCESS", "文件导入治理", string.Format("成功导入 [{0}]（有效数据 {1} 行，字段 {2} 个）", Path.GetFileName(filePath), ds.Rows.Count, ds.Columns.Count));
            return outWs.Name;
        }

        public void ActionOpenMysqlDialog()
        {
            AnalysisDataset mysqlDs;
            if (NativeDialogs.ShowMysqlDialog(out mysqlDs) && mysqlDs != null)
            {
                Excel.Worksheet baseWs = EnsureActiveWorkbookAndSheet();
                RecordUndoSnapshot("连接MySQL模型", false);
                Excel.Workbook wb = (Excel.Workbook)baseWs.Parent;
                Excel.Worksheet outWs = FindOrCreateAnalysisSheet(wb, "数棱_MySQL分析");
                ((Excel._Worksheet)outWs).Activate();
                BindDatasetToSheet(outWs, mysqlDs);
                Log("SUCCESS", "MySQL实时连接", "已载入 " + mysqlDs.Name);
            }
        }

        public string ConnectMysqlAndLoadReport(string host, int port, string user, string password, string database, string objectName)
        {
            string defDb;
            List<string> dbs;
            List<string> objs = DataProvidersAndGovernance.ConnectGatewayMysqlAndListObjects(host, port, user, password, out defDb, out dbs);
            string targetDb = !string.IsNullOrEmpty(database) ? database : defDb;
            List<string> dbObjs = DataProvidersAndGovernance.ListMysqlObjectsForDatabase(host, port, user, password, targetDb);
            AnalysisDataset mysqlDs = DataProvidersAndGovernance.LoadMysqlObjectDirectOrGateway(host, port, user, password, targetDb, objectName);

            Excel.Worksheet baseWs = EnsureActiveWorkbookAndSheet();
            RecordUndoSnapshot("连接MySQL模型", false);
            Excel.Workbook wb = (Excel.Workbook)baseWs.Parent;
            Excel.Worksheet outWs = FindOrCreateAnalysisSheet(wb, "数棱_MySQL分析");
            ((Excel._Worksheet)outWs).Activate();
            BindDatasetToSheet(outWs, mysqlDs);
            Log("SUCCESS", "MySQL实时连接", "已载入 " + mysqlDs.Name);
            return string.Format("OK:Sheet={0}|DB={1}|Dbs={2}|Objs={3}|Rows={4}|Cols={5}",
                outWs.Name, targetDb, dbs.Count, dbObjs.Count > 0 ? dbObjs.Count : objs.Count, mysqlDs.Rows.Count, mysqlDs.Columns.Count);
        }

        private void OnBtnUnbindSheet()
        {
            SheetReportBinding b = GetActiveBinding();
            if (b != null)
            {
                RecordUndoSnapshot("解除数据源绑定", false);
                _bindingsBySheet.Remove(b.SheetName);
                RefreshAllTaskPanes();
                Log("INFO", "数据源", "已解除工作表 [" + b.SheetName + "] 的动态数据源绑定，保留静态表格内容。");
            }
        }

        private void OnBtnRefreshAll()
        {
            if (_excelApp == null || _excelApp.ActiveWorkbook == null) return;
            Excel.Workbook wb = _excelApp.ActiveWorkbook;
            int cnt = 0;
            HashSet<string> reloadedDsIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (Excel.Worksheet ws in wb.Worksheets)
            {
                SheetReportBinding b = GetBindingForWorksheet(ws);
                if (b != null && !b.IsPassiveDetailBinding)
                {
                    AnalysisDataset ds = GetDataset(b.DatasetId);
                    if (ds != null && !reloadedDsIds.Contains(ds.DatasetId))
                    {
                        ReloadDatasetFromOriginSheetIfPresent(wb, ds, ws.Name);
                        reloadedDsIds.Add(ds.DatasetId);
                    }
                    RefreshBindingIfAllowed(ws, b, true);
                    cnt++;
                }
            }
            NotifyActiveSheetDataChanged();
            Log("SUCCESS", "全部刷新", string.Format("已跨表重载源数据并刷新工作簿内 {0} 张数棱智析动态报表。", cnt));
        }

        private void ActionRefreshActive()
        {
            SheetReportBinding b = EnsureBoundOrAutoInsert();
            if (b != null)
            {
                if (b.IsPassiveDetailBinding)
                {
                    NotifyActiveSheetDataChanged();
                    Log("SUCCESS", "刷新面板", "已重新扫描当前工作表并同步刷新右侧行/列与度量字段列表。");
                    return;
                }
                Excel.Worksheet ws = (Excel.Worksheet)_excelApp.ActiveSheet;
                ReloadDatasetFromOriginSheetIfPresent((Excel.Workbook)ws.Parent, GetDataset(b.DatasetId), ws.Name);
                RefreshBindingIfAllowed(ws, b, true);
                Log("SUCCESS", "刷新", "已同步源表最新变动并刷新当前报表。");
            }
        }

        public void ActionPickAnySheetAndGovern()
        {
            Excel.Worksheet curWs = EnsureActiveWorkbookAndSheet();
            Excel.Workbook wb = (Excel.Workbook)curWs.Parent;
            List<string> names = new List<string>();
            foreach (Excel.Worksheet s in wb.Worksheets) names.Add(s.Name);

            string pickedName;
            if (!NativeDialogs.ShowPickWorksheetDialog(names, curWs.Name, out pickedName)) return;
            Excel.Worksheet srcWs = AiOfficeAndCrossSheetEngine.FindSheet(wb, pickedName);
            if (srcWs == null || srcWs.UsedRange == null || srcWs.UsedRange.Rows.Count < 2)
            {
                MessageBox.Show("所选工作表 [" + pickedName + "] 无足够数据区域。", "跨Sheet治理提示");
                return;
            }
            try
            {
                AnalysisDataset cleaned = DataProvidersAndGovernance.AnalyzeAndCleanExcelRange(
                    srcWs.UsedRange, srcWs.Name, new LocalExcelCleanConfig()
                );
                RecordUndoSnapshot("跨Sheet治理工作表", false);
                Excel.Worksheet outWs = FindOrCreateAnalysisSheet(wb, "数棱分析_" + TruncateName(srcWs.Name, 14));
                ((Excel._Worksheet)outWs).Activate();
                BindDatasetToSheet(outWs, cleaned);
                Log("SUCCESS", "跨Sheet治理", string.Format("已从工作表 [{0}] 跨表读取并生成透视分析表 [{1}]。", srcWs.Name, outWs.Name));
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "跨Sheet治理失败", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private void OnBtnResetLayout()
        {
            SheetReportBinding b = GetActiveBinding();
            if (b == null) return;
            AnalysisDataset ds = GetDataset(b.DatasetId);
            if (ds == null) return;
            RecordUndoSnapshot("重置分析布局");
            b.CurrentLayout = OlapAndPlanningEngine.BuildSmartInitialLayout(ds);
            RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, true);
            Log("INFO", "重置数据源", "已恢复初始分析布局。");
        }

        private void OnBtnOpenPrompts()
        {
            SheetReportBinding b = EnsureBoundOrAutoInsert();
            if (b == null) return;
            PromptVariableSet nextPrompts;
            bool broadcastAll;
            if (NativeDialogs.ShowPromptsDialog(b.CurrentLayout.Prompts, out nextPrompts, out broadcastAll))
            {
                RecordUndoSnapshot("修改参数变量提示");
                _undoCaptureDepth++;
                try
                {
                    b.CurrentLayout.Prompts = nextPrompts;
                    RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, false);
                    if (broadcastAll)
                    {
                        BroadcastActiveFiltersToAllSheets();
                    }
                    else
                    {
                        Log("SUCCESS", "变量提示", "已应用提示变量：大区=" + nextPrompts.RegionFilter + "，币种=" + nextPrompts.CurrencyLabel);
                    }
                }
                finally { _undoCaptureDepth--; }
            }
        }

        private void OnBtnResetPrompts()
        {
            SheetReportBinding b = GetActiveBinding();
            if (b == null) return;
            RecordUndoSnapshot("重置参数提示");
            b.CurrentLayout.Prompts = new PromptVariableSet();
            RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, false);
            Log("INFO", "变量提示", "已重置全部提示变量。");
        }

        private void OnBtnFilterByMember()
        {
            SheetReportBinding b = EnsureBoundOrAutoInsert();
            if (b == null) return;
            CellSemanticMeta meta = GetSelectedCellMeta(b);
            string defDim = meta != null && !string.IsNullOrEmpty(meta.DimensionKey)
                ? meta.DimensionKey
                : (b.CurrentLayout.RowDimensions.Count > 0 ? b.CurrentLayout.RowDimensions[0] : "");
            ActionOpenMemberFilterForDimension(defDim);
        }

        public void ActionOpenMemberFilterForDimension(string dimKey)
        {
            SheetReportBinding b = EnsureBoundOrAutoInsert();
            if (b == null) return;
            AnalysisDataset ds = GetDataset(b.DatasetId);
            string chosenDim;
            HashSet<string> chosenSet;
            if (NativeDialogs.ShowMemberFilterDialog(ds, dimKey, b.CurrentLayout.AllowedMembersByField, out chosenDim, out chosenSet))
            {
                RecordUndoSnapshot("成员勾选过滤");
                if (chosenSet.Count == 0) b.CurrentLayout.AllowedMembersByField.Remove(chosenDim);
                else b.CurrentLayout.AllowedMembersByField[chosenDim] = chosenSet;
                RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, false);
                Log("INFO", "成员过滤", "已更新维度 [" + chosenDim + "] 的成员筛选。");
            }
        }

        private void ActionKeepSelectedMember(bool removeDimFromAxis)
        {
            SheetReportBinding b = GetActiveBinding();
            CellSemanticMeta meta = GetSelectedCellMeta(b);
            if (b == null || meta == null) return;
            ApplyKeepOnMeta(b, meta, removeDimFromAxis);
        }

        private string ApplyKeepOnMeta(SheetReportBinding b, CellSemanticMeta meta, bool removeDimFromAxis)
        {
            if (b == null || meta == null) return "NO_TARGET_META";
            AnalysisDataset ds = GetDataset(b.DatasetId);
            if (string.IsNullOrEmpty(meta.DimensionKey) && meta.DimensionFilterContext.Count == 0)
            {
                return "NO_MEMBER_ON_CELL";
            }
            RecordUndoSnapshot(removeDimFromAxis ? "背景切片并移出轴" : "仅保留选中成员");

            string slicedDim = null;
            if (!string.IsNullOrEmpty(meta.DimensionKey) && !string.IsNullOrEmpty(meta.MemberRawValue))
            {
                slicedDim = meta.DimensionKey;
                b.CurrentLayout.AllowedMembersByField[meta.DimensionKey] = new HashSet<string>(new string[] { meta.MemberRawValue }, StringComparer.OrdinalIgnoreCase);
            }
            else if (meta.DimensionFilterContext.Count > 0)
            {
                foreach (KeyValuePair<string, string> kv in meta.DimensionFilterContext)
                {
                    if (slicedDim == null) slicedDim = kv.Key;
                    b.CurrentLayout.AllowedMembersByField[kv.Key] = new HashSet<string>(new string[] { kv.Value }, StringComparer.OrdinalIgnoreCase);
                }
            }

            if (removeDimFromAxis && !string.IsNullOrEmpty(slicedDim))
            {
                if (b.CurrentLayout.RowDimensions.Contains(slicedDim))
                {
                    DataColumnDef cd = ds != null ? ds.FindColumn(slicedDim) : null;
                    b.CurrentLayout.RowDimensions.Remove(slicedDim);
                    if (b.CurrentLayout.RowDimensions.Count == 0 && cd != null && !string.IsNullOrEmpty(cd.ChildHierarchyKey))
                    {
                        b.CurrentLayout.RowDimensions.Add(cd.ChildHierarchyKey);
                    }
                    else if (b.CurrentLayout.RowDimensions.Count == 0 && ds != null)
                    {
                        for (int i = 0; i < ds.Columns.Count; i++)
                        {
                            if (ds.Columns[i].Role == FieldSemanticRole.Dimension &&
                                !string.Equals(ds.Columns[i].Key, slicedDim, StringComparison.OrdinalIgnoreCase) &&
                                !b.CurrentLayout.ColDimensions.Contains(ds.Columns[i].Key))
                            {
                                b.CurrentLayout.RowDimensions.Add(ds.Columns[i].Key);
                                break;
                            }
                        }
                    }
                }
                else if (b.CurrentLayout.ColDimensions.Contains(slicedDim))
                {
                    b.CurrentLayout.ColDimensions.Remove(slicedDim);
                }
            }

            RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, false);
            Log("INFO", "切片保留", removeDimFromAxis
                ? "已按选中成员背景切片并将该维度移出行列轴（点击【回退上一步】或【恢复初始状态】可随时恢复）。"
                : "已仅保留选中成员（点击【回退上一步】、右键取消过滤或右侧 × 可随时恢复）。");
            return "OK:" + slicedDim;
        }

        private void ActionExcludeSelectedMember()
        {
            SheetReportBinding b = GetActiveBinding();
            CellSemanticMeta meta = GetSelectedCellMeta(b);
            if (b == null || meta == null) return;
            ApplyExcludeOnMeta(b, meta);
        }

        private string ApplyExcludeOnMeta(SheetReportBinding b, CellSemanticMeta meta)
        {
            if (b == null || meta == null) return "NO_TARGET_META";
            string dKey = meta.DimensionKey;
            string mVal = meta.MemberRawValue;
            if ((string.IsNullOrEmpty(dKey) || string.IsNullOrEmpty(mVal)) && meta.DimensionFilterContext.Count > 0)
            {
                foreach (KeyValuePair<string, string> kv in meta.DimensionFilterContext)
                {
                    dKey = kv.Key;
                    mVal = kv.Value;
                    break;
                }
            }
            if (string.IsNullOrEmpty(dKey) || string.IsNullOrEmpty(mVal)) return "NO_MEMBER_ON_CELL";

            RecordUndoSnapshot("排除成员 " + mVal);
            HashSet<string> ex;
            if (!b.CurrentLayout.ExcludedMembersByField.TryGetValue(dKey, out ex))
            {
                ex = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                b.CurrentLayout.ExcludedMembersByField[dKey] = ex;
            }
            ex.Add(mVal);
            RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, false);
            Log("INFO", "排除成员", "已排除成员：" + mVal + "（点击【回退上一步】、右键取消过滤或点右侧 × 可恢复）。");
            return "OK:" + dKey + "!=" + mVal;
        }

        private void ActionClearSelectedDimensionFilter()
        {
            SheetReportBinding b = GetActiveBinding();
            if (b == null) return;
            CellSemanticMeta meta = GetSelectedCellMeta(b);
            if (meta != null && !string.IsNullOrEmpty(meta.DimensionKey))
            {
                ActionClearFieldFilter(meta.DimensionKey);
                return;
            }
            if (meta != null && meta.DimensionFilterContext.Count > 0)
            {
                RecordUndoSnapshot("取消维度过滤");
                foreach (KeyValuePair<string, string> kv in meta.DimensionFilterContext)
                {
                    b.CurrentLayout.AllowedMembersByField.Remove(kv.Key);
                    b.CurrentLayout.ExcludedMembersByField.Remove(kv.Key);
                }
                RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, false);
                Log("INFO", "取消过滤", "已移除选中单元格关联维度的过滤限制。");
                return;
            }
            RecordUndoSnapshot("取消维度过滤");
            b.CurrentLayout.AllowedMembersByField.Clear();
            b.CurrentLayout.ExcludedMembersByField.Clear();
            RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, false);
            Log("INFO", "取消过滤", "已恢复当前报表被保留/排除的维度成员。");
        }

        public void ActionClearMeasureCondition()
        {
            SheetReportBinding b = GetActiveBinding();
            if (b == null || b.CurrentLayout.MeasureFilter == null) return;
            RecordUndoSnapshot("取消度量条件过滤");
            b.CurrentLayout.MeasureFilter = null;
            RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, false);
            Log("INFO", "停用条件过滤", "已取消度量条件过滤，恢复全部成员行。");
        }

        public void ActionClearSort()
        {
            SheetReportBinding b = GetActiveBinding();
            if (b == null) return;
            RecordUndoSnapshot("取消排序");
            b.CurrentLayout.SortTargetKey = "";
            RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, false);
            Log("INFO", "取消排序", "已取消度量排序，恢复默认维度成员顺序。");
        }

        public void ActionClearDynamicCalc()
        {
            SetDynCalc(DynamicCalcKind.None);
        }

        private void ActionRemoveSelectedDrilldown()
        {
            SheetReportBinding b = GetActiveBinding();
            if (b == null) return;
            CellSemanticMeta meta = GetSelectedCellMeta(b);
            string targetDim = meta != null ? meta.DimensionKey : null;
            RecordUndoSnapshot("移除维度下钻");
            if (!string.IsNullOrEmpty(targetDim) && b.CurrentLayout.ColDimensions.Contains(targetDim))
            {
                b.CurrentLayout.ColDimensions.Remove(targetDim);
            }
            else if (!string.IsNullOrEmpty(targetDim) && b.CurrentLayout.RowDimensions.Contains(targetDim) && b.CurrentLayout.RowDimensions.Count > 1)
            {
                b.CurrentLayout.RowDimensions.Remove(targetDim);
            }
            else if (b.CurrentLayout.RowDimensions.Count > 1)
            {
                b.CurrentLayout.RowDimensions.RemoveAt(b.CurrentLayout.RowDimensions.Count - 1);
            }
            else if (b.CurrentLayout.ColDimensions.Count > 0)
            {
                b.CurrentLayout.ColDimensions.RemoveAt(b.CurrentLayout.ColDimensions.Count - 1);
            }
            RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, false);
            Log("INFO", "移除下钻", "已移除选中维度展开。");
        }

        private void ActionRemoveCustomCalcColumns()
        {
            SheetReportBinding b = GetActiveBinding();
            if (b == null) return;
            CellSemanticMeta meta = GetSelectedCellMeta(b);
            RecordUndoSnapshot("移除自定义计算列");
            int removed = 0;
            if (meta != null && !string.IsNullOrEmpty(meta.MeasureKey))
            {
                removed = b.CurrentLayout.Measures.RemoveAll(delegate(SelectedMeasureItem m)
                {
                    return m.IsCustomCalc && string.Equals(m.FieldKey, meta.MeasureKey, StringComparison.OrdinalIgnoreCase);
                });
            }
            if (removed == 0)
            {
                removed = b.CurrentLayout.Measures.RemoveAll(delegate(SelectedMeasureItem m) { return m.IsCustomCalc; });
            }
            RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, false);
            Log("INFO", "移除计算列", string.Format("已移除 {0} 个自定义计算度量列。", removed));
        }

        private void ActionOpenAlertThresholdDialog()
        {
            SheetReportBinding b = EnsureBoundOrAutoInsert();
            if (b == null) return;
            AlertThresholdRule nextRule;
            if (NativeDialogs.ShowAlertThresholdDialog(b.CurrentLayout.Measures, b.CurrentLayout.ExceptionRule, out nextRule))
            {
                RecordUndoSnapshot(nextRule.Enabled ? "启用红绿灯预警" : "停用红绿灯预警");
                b.CurrentLayout.ExceptionRule = nextRule.Enabled ? nextRule : null;
                RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, false);
                Log("INFO", "红绿灯预警", nextRule.Enabled ? "已启用红绿灯阈值三色预警。" : "已停用红绿灯阈值预警高亮。");
            }
        }

        private void OnBtnShowQueryProperties()
        {
            SheetReportBinding b = EnsureBoundOrAutoInsert();
            if (b == null) return;
            NativeDialogs.ShowQueryPropertiesDialog(GetDataset(b.DatasetId), b, _undoMgr.UndoCount, _undoMgr.RedoCount);
        }

        private void ActionToggleActiveFilterBanner()
        {
            SheetReportBinding b = EnsureBoundOrAutoInsert();
            if (b == null) return;
            RecordUndoSnapshot("切换筛选摘要栏");
            b.CurrentLayout.ShowActiveFilterBanner = !b.CurrentLayout.ShowActiveFilterBanner;
            RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, true);
        }

        private void ActionClearAllSheetComments()
        {
            SheetReportBinding b = GetActiveBinding();
            if (b == null) return;
            RecordUndoSnapshot("清空全表批注");
            List<string> toRemove = new List<string>();
            foreach (KeyValuePair<string, SemanticCommentEntry> kv in _commentsMap)
            {
                if (string.Equals(kv.Value.DatasetId, b.DatasetId, StringComparison.OrdinalIgnoreCase))
                    toRemove.Add(kv.Key);
            }
            for (int i = 0; i < toRemove.Count; i++) _commentsMap.Remove(toRemove[i]);
            PersistenceStore.SaveComments(_commentsMap);
            RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, true);
            Log("INFO", "清空批注", string.Format("已清空当前数据源全部 {0} 条业务批注。", toRemove.Count));
        }

        public void ActionUnlockAllCells()
        {
            SheetReportBinding b = GetActiveBinding();
            if (b == null) return;
            RecordUndoSnapshot("解除全表单元格锁定");
            int cnt = b.LockedSemanticKeys.Count;
            b.LockedSemanticKeys.Clear();
            RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, true);
            Log("INFO", "全部解锁", string.Format("已一键解除 {0} 处计划单元格锁定。", cnt));
        }

        private void ActionUnfreezePanes()
        {
            if (_excelApp == null || _excelApp.ActiveWindow == null) return;
            RecordUndoSnapshot("取消冻结窗格");
            _excelApp.ActiveWindow.FreezePanes = false;
            Log("INFO", "取消冻结", "已取消当前窗口标题冻结窗格。");
        }

        private void OnBtnFilterByMeasure()
        {
            SheetReportBinding b = EnsureBoundOrAutoInsert();
            if (b == null) return;
            MeasureFilterRule rule;
            if (NativeDialogs.ShowMeasureFilterDialog(b.CurrentLayout.Measures, out rule))
            {
                RecordUndoSnapshot("度量条件过滤");
                b.CurrentLayout.MeasureFilter = rule;
                RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, false);
                Log("INFO", "度量过滤", string.Format("已应用度量过滤：{0} {1}", rule.Operator, rule.Value));
            }
        }

        private void OnBtnClearAllFilters()
        {
            SheetReportBinding b = GetActiveBinding();
            if (b == null) return;
            RecordUndoSnapshot("清除全部过滤");
            b.CurrentLayout.AllowedMembersByField.Clear();
            b.CurrentLayout.ExcludedMembersByField.Clear();
            b.CurrentLayout.MeasureFilter = null;
            RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, false);
            Log("INFO", "清除过滤", "已清空全部维度与度量过滤条件。");
        }

        public void ActionClearFieldFilter(string fieldKey)
        {
            SheetReportBinding b = GetActiveBinding();
            if (b == null) return;
            RecordUndoSnapshot("取消字段过滤");
            b.CurrentLayout.AllowedMembersByField.Remove(fieldKey);
            b.CurrentLayout.ExcludedMembersByField.Remove(fieldKey);
            RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, false);
        }

        private void ActionSort(bool asc)
        {
            SheetReportBinding b = EnsureBoundOrAutoInsert();
            if (b == null) return;
            CellSemanticMeta meta = GetSelectedCellMeta(b);
            RecordUndoSnapshot(asc ? "升序排序" : "降序排序");
            if (meta != null && !string.IsNullOrEmpty(meta.MeasureKey))
                b.CurrentLayout.SortTargetKey = meta.MeasureKey;
            else if (b.CurrentLayout.Measures.Count > 0)
                b.CurrentLayout.SortTargetKey = b.CurrentLayout.Measures[0].FieldKey;
            else
                b.CurrentLayout.SortTargetKey = "__DIM__";

            b.CurrentLayout.SortColTupleKey = (meta != null && meta.CellRole == RenderedCellRole.DataCell && !string.IsNullOrEmpty(meta.ColTupleKey))
                ? meta.ColTupleKey
                : "";
            b.CurrentLayout.SortAscending = asc;
            RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, false);
            Log("INFO", "排序", "已按 [" + b.CurrentLayout.SortTargetKey + (string.IsNullOrEmpty(b.CurrentLayout.SortColTupleKey) ? "" : (" @ " + b.CurrentLayout.SortColTupleKey)) + "] 执行" + (asc ? "升序" : "降序") + "排序。");
        }

        private void OnBtnSortClear()
        {
            SheetReportBinding b = GetActiveBinding();
            if (b == null) return;
            RecordUndoSnapshot("取消排序");
            b.CurrentLayout.SortTargetKey = "";
            b.CurrentLayout.SortColTupleKey = "";
            RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, false);
        }

        private void OnBtnToggleCompactHierarchy()
        {
            SheetReportBinding b = EnsureBoundOrAutoInsert();
            if (b == null) return;
            RecordUndoSnapshot("切换树形紧凑层级");
            b.CurrentLayout.CompactHierarchyInRows = !b.CurrentLayout.CompactHierarchyInRows;
            RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, false);
        }

        public void ActionOpenCustomCalcDialog()
        {
            SheetReportBinding b = EnsureBoundOrAutoInsert();
            if (b == null) return;
            AnalysisDataset ds = GetDataset(b.DatasetId);
            CustomCalculatedMeasure calc;
            if (NativeDialogs.ShowCustomCalcDialog(ds, out calc) && calc != null)
            {
                RecordUndoSnapshot("新增计算列 " + calc.Name);
                b.CurrentLayout.Measures.Add(new SelectedMeasureItem
                {
                    FieldKey = calc.Id,
                    Label = calc.Name,
                    Aggregation = AggKind.SUM,
                    IsCustomCalc = true,
                    CustomCalc = calc
                });
                RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, false);
                Log("SUCCESS", "计算列", "已新增自定义计算度量列：" + calc.Name);
            }
        }

        private void SetDynCalc(DynamicCalcKind kind)
        {
            SheetReportBinding b = EnsureBoundOrAutoInsert();
            if (b == null) return;
            RecordUndoSnapshot("切换动态计算");
            b.CurrentLayout.DynamicCalc = kind;
            RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, false);
            Log("INFO", "动态计算", "动态计算模式切换为：" + kind);
        }

        private void SetMemberDisplay(MemberDisplayMode m)
        {
            SheetReportBinding b = EnsureBoundOrAutoInsert();
            if (b == null) return;
            RecordUndoSnapshot("切换成员显示格式");
            b.CurrentLayout.MemberDisplay = m;
            RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, false);
        }

        private void SetMeasureFormat(string fmt, int dec)
        {
            SheetReportBinding b = EnsureBoundOrAutoInsert();
            if (b == null) return;
            RecordUndoSnapshot("切换数值格式");
            b.CurrentLayout.NumberFormatKind = fmt;
            b.CurrentLayout.DecimalPlaces = dec;
            RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, false);
        }

        public void ActionSetScalingDivisor(double div)
        {
            SheetReportBinding b = EnsureBoundOrAutoInsert();
            if (b == null) return;
            RecordUndoSnapshot("切换缩放单位");
            b.CurrentLayout.ScalingDivisor = div;
            RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, false);
        }

        private void OnBtnToggleGrandTotal()
        {
            SheetReportBinding b = EnsureBoundOrAutoInsert();
            if (b == null) return;
            RecordUndoSnapshot("显示/隐藏总计行");
            b.CurrentLayout.ShowGrandTotalRow = !b.CurrentLayout.ShowGrandTotalRow;
            RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, false);
        }

        private void OnBtnToggleRowTotal()
        {
            SheetReportBinding b = EnsureBoundOrAutoInsert();
            if (b == null) return;
            RecordUndoSnapshot("显示/隐藏行汇总列");
            b.CurrentLayout.ShowRowTotalCol = !b.CurrentLayout.ShowRowTotalCol;
            RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, false);
        }

        private void SetTotalsPos(bool top)
        {
            SheetReportBinding b = EnsureBoundOrAutoInsert();
            if (b == null) return;
            RecordUndoSnapshot("调整总计行位置");
            b.CurrentLayout.ShowGrandTotalRow = true;
            b.CurrentLayout.TotalsAtTop = top;
            RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, false);
        }

        private void OnBtnNewComment()
        {
            SheetReportBinding b = EnsureBoundOrAutoInsert();
            if (b == null) return;
            Excel.Range sel = _excelApp.Selection as Excel.Range;
            if (sel == null) return;
            Excel.Range cell = (Excel.Range)sel.Cells[1, 1];
            string a1 = ExcelSheetRenderer.ToA1(cell.Row, cell.Column);
            CellSemanticMeta meta;
            b.RenderedCellsByA1.TryGetValue(a1, out meta);
            string semKey = (meta != null && !string.IsNullOrEmpty(meta.SemanticIntersectionKey))
                ? meta.SemanticIntersectionKey
                : (b.DatasetId + "|CELL|" + a1);

            SemanticCommentEntry existing;
            _commentsMap.TryGetValue(semKey, out existing);
            string inputText;
            if (NativeDialogs.ShowCommentInputDialog(existing != null ? existing.Text : "", out inputText))
            {
                AddSemanticCommentAtCell(a1, inputText);
            }
        }

        private void OnBtnDeleteComment()
        {
            SheetReportBinding b = GetActiveBinding();
            Excel.Range sel = _excelApp != null ? _excelApp.Selection as Excel.Range : null;
            if (sel == null) return;
            RecordUndoSnapshot("删除单元格批注", true);
            Excel.Range cell = (Excel.Range)sel.Cells[1, 1];
            cell.ClearComments();
            if (b != null)
            {
                string a1 = ExcelSheetRenderer.ToA1(cell.Row, cell.Column);
                CellSemanticMeta meta;
                if (b.RenderedCellsByA1.TryGetValue(a1, out meta) && !string.IsNullOrEmpty(meta.SemanticIntersectionKey))
                {
                    _commentsMap.Remove(meta.SemanticIntersectionKey);
                    PersistenceStore.SaveComments(_commentsMap);
                }
            }
            Log("INFO", "删除批注", "已删除当前单元格语义批注。");
        }

        private void OnBtnToggleComments()
        {
            if (_excelApp == null) return;
            _commentsVisible = !_commentsVisible;
            _excelApp.DisplayCommentIndicator = _commentsVisible
                ? Excel.XlCommentDisplayMode.xlCommentAndIndicator
                : Excel.XlCommentDisplayMode.xlCommentIndicatorOnly;
            Log("INFO", "批注显示", _commentsVisible ? "已展开显示工作表全部批注浮窗。" : "已收起批注浮窗（仅保留红角标）。");
        }

        public void ActionSavePlanningData() { SavePlanningDataOnActiveSheet(); }
        public void ActionRecalculatePlanning() { RecalculatePlanningOnActiveSheet(); }

        private void OnBtnLockUnlockCell()
        {
            if (_excelApp == null) return;
            Excel.Range sel = _excelApp.Selection as Excel.Range;
            if (sel == null) return;
            Excel.Range first = (Excel.Range)sel.Cells[1, 1];
            ToggleLockAtCell(ExcelSheetRenderer.ToA1(first.Row, first.Column));
        }

        public void ActionSetPlanningMode(bool edit) { EnablePlanningChangeMode(edit); }

        private void OnBtnPlanRollback()
        {
            SheetReportBinding b = GetActiveBinding();
            if (b == null) return;
            RecordUndoSnapshot("回退未保存计划修改");
            b.UnsavedPlanningDeltaBySemanticKey.Clear();
            RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, true);
            Log("INFO", "计划回退", "已放弃未保存的计划调整，恢复至上次保存数值。");
        }

        private void AdjustSelectedPlanningCellsByFactor(double factor)
        {
            SheetReportBinding b = EnsureBoundOrAutoInsert();
            if (b == null || _excelApp == null) return;
            if (b.WorkStatus == WorkStatusState.Approved)
            {
                MessageBox.Show("当前工作状态为【已审批锁定】，禁止执行预测调整。", "工作状态受控");
                return;
            }
            RecordUndoSnapshot("快捷预测调整");
            _undoCaptureDepth++;
            try
            {
                b.PlanningEditMode = true;
                Excel.Range sel = _excelApp.Selection as Excel.Range;
                if (sel == null) return;

                int adjusted = 0;
                foreach (Excel.Range cell in sel.Cells)
                {
                    string a1 = ExcelSheetRenderer.ToA1(cell.Row, cell.Column);
                    CellSemanticMeta meta;
                    if (b.RenderedCellsByA1.TryGetValue(a1, out meta) &&
                        meta.CellRole == RenderedCellRole.DataCell &&
                        !string.IsNullOrEmpty(meta.SemanticIntersectionKey) &&
                        !b.LockedSemanticKeys.Contains(meta.SemanticIntersectionKey))
                    {
                        cell.Value2 = Math.Round(meta.NumericValue * factor, 2);
                        adjusted++;
                    }
                }
                if (adjusted > 0)
                {
                    RecalculatePlanningOnActiveSheet();
                }
            }
            finally { _undoCaptureDepth--; }
        }

        private void OnTogglePauseRefresh(bool pressed)
        {
            SheetReportBinding b = EnsureBoundOrAutoInsert();
            if (b == null) return;
            b.PauseRefresh = pressed;
            if (!pressed)
            {
                RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, true);
                Log("SUCCESS", "恢复刷新", "已退出暂停刷新并一次性执行全部挂起的布局变更。");
            }
            else
            {
                Log("INFO", "暂停刷新", "已开启暂停刷新：您可以在右侧连续调整多个字段，取消勾选后统一刷新。");
            }
        }

        private void ActionDrillThrough()
        {
            SheetReportBinding b = GetActiveBinding();
            CellSemanticMeta meta = GetSelectedCellMeta(b);
            if (b == null || meta == null) return;
            AnalysisDataset ds = GetDataset(b.DatasetId);
            if (ds == null) return;
            RecordUndoSnapshot("穿透底层明细表");
            Excel.Worksheet ws = (Excel.Worksheet)_excelApp.ActiveSheet;
            ExcelSheetRenderer.CreateDrillThroughDetailSheet((Excel.Workbook)ws.Parent, ds, meta);
            Log("SUCCESS", "明细穿透", "已创建底层明细穿透工作表（点击【回退上一步】可自动撤回删除）。");
        }

        private void OnBtnToggleDetailMode()
        {
            SheetReportBinding b = EnsureBoundOrAutoInsert();
            if (b == null) return;
            ActionSetDetailMode(!b.CurrentLayout.IsDetailMode);
        }

        private void OnBtnFreezePanes()
        {
            SheetReportBinding b = GetActiveBinding();
            if (b == null || _excelApp == null || _excelApp.ActiveWindow == null) return;
            RecordUndoSnapshot("冻结标题窗格");
            _excelApp.ActiveWindow.FreezePanes = false;
            Excel.Worksheet ws = (Excel.Worksheet)_excelApp.ActiveSheet;
            int freezeRow = b.LastStartRow + Math.Max(1, b.CurrentLayout.ColDimensions.Count + 1);
            int freezeCol = Math.Max(1, b.CurrentLayout.RowDimensions.Count) + 1;
            ((Excel.Range)ws.Cells[freezeRow, freezeCol]).Select();
            _excelApp.ActiveWindow.FreezePanes = true;
            Log("INFO", "冻结窗格", "已冻结表头与行维度列。");
        }

        private void OnBtnCreateStaticCopy()
        {
            if (_excelApp == null || _excelApp.ActiveSheet == null) return;
            RecordUndoSnapshot("生成静态汇报副本");
            Excel.Worksheet src = (Excel.Worksheet)_excelApp.ActiveSheet;
            Excel.Workbook wb = (Excel.Workbook)src.Parent;
            src.Copy(Type.Missing, wb.Worksheets[wb.Worksheets.Count]);
            Excel.Worksheet copyWs = (Excel.Worksheet)_excelApp.ActiveSheet;
            try
            {
                Excel.Range used = copyWs.UsedRange;
                if (used != null) used.Value2 = used.Value2;
            }
            catch { }
            try { copyWs.Name = "静态汇报_" + DateTime.Now.ToString("HHmmss"); } catch { }
            Log("SUCCESS", "静态副本", "已生成脱离动态绑定且公式固化为静态值的工作表副本：" + copyWs.Name);
        }

        public string ExportActiveReportToFile(string outputPath)
        {
            if (_excelApp == null || _excelApp.ActiveSheet == null) return "ERR:NO_ACTIVE_SHEET";
            try
            {
                Excel.Worksheet ws = (Excel.Worksheet)_excelApp.ActiveSheet;
                string saved = ExcelSheetRenderer.ExportWorksheetAsStandaloneFile(ws, outputPath);
                Log("SUCCESS", "静态导出", "已导出独立交付文件：" + saved);
                return "OK:" + saved;
            }
            catch (Exception ex)
            {
                return "ERR:" + ex.Message;
            }
        }

        public void ActionExportStandaloneWorkbook()
        {
            if (_excelApp == null || _excelApp.ActiveSheet == null) return;
            Excel.Worksheet ws = (Excel.Worksheet)_excelApp.ActiveSheet;
            using (SaveFileDialog sfd = new SaveFileDialog())
            {
                sfd.Title = "导出可外发交付的静态工作簿 / PDF";
                sfd.Filter = "Excel 静态工作簿 (*.xlsx)|*.xlsx|PDF 汇报文档 (*.pdf)|*.pdf";
                sfd.FileName = ws.Name + "_静态交付_" + DateTime.Now.ToString("yyyyMMdd_HHmm") + ".xlsx";
                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    try
                    {
                        string saved = ExcelSheetRenderer.ExportWorksheetAsStandaloneFile(ws, sfd.FileName);
                        Log("SUCCESS", "静态导出", "已导出独立交付文件：" + saved);
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show(ex.Message, "导出失败", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
            }
        }

        public void ActionSetDetailMode(bool detail)
        {
            SheetReportBinding b = EnsureBoundOrAutoInsert();
            if (b == null) return;
            RecordUndoSnapshot(detail ? "切换为明细视图" : "切换为交叉视图");
            b.CurrentLayout.IsDetailMode = detail;
            RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, false);
        }

        public void ActionMoveField(string fieldKey, string targetAxis)
        {
            MoveOrDropField(fieldKey, targetAxis, -1);
        }

        public string MoveOrDropField(string fieldKey, string targetAxis, int insertIndex)
        {
            SheetReportBinding b = GetActiveBinding();
            if (b == null) return "NO_BINDING";
            AnalysisDataset ds = GetDataset(b.DatasetId);
            if (ds == null) return "NO_DS";
            if (string.IsNullOrEmpty(fieldKey)) return "EMPTY_KEY";

            string axis = (targetAxis ?? "FREE").Trim().ToUpperInvariant();
            if (axis != "ROW" && axis != "COL" && axis != "MEASURE" && axis != "FREE" && axis != "CROSSTAB")
            {
                return "ERR:INVALID_AXIS:" + axis;
            }

            DataColumnDef col = ds.FindColumn(fieldKey);
            string canonicalKey = col != null ? col.Key : fieldKey;

            // Preserve existing measure configuration if moving/reordering an existing measure or custom calculation
            SelectedMeasureItem existingMeasure = null;
            for (int i = 0; i < b.CurrentLayout.Measures.Count; i++)
            {
                if (string.Equals(b.CurrentLayout.Measures[i].FieldKey, canonicalKey, StringComparison.OrdinalIgnoreCase))
                {
                    existingMeasure = b.CurrentLayout.Measures[i].Clone();
                    break;
                }
            }

            bool wasInRow = false;
            for (int i = 0; i < b.CurrentLayout.RowDimensions.Count; i++)
            {
                if (string.Equals(b.CurrentLayout.RowDimensions[i], canonicalKey, StringComparison.OrdinalIgnoreCase)) { wasInRow = true; break; }
            }
            bool wasInCol = false;
            for (int i = 0; i < b.CurrentLayout.ColDimensions.Count; i++)
            {
                if (string.Equals(b.CurrentLayout.ColDimensions[i], canonicalKey, StringComparison.OrdinalIgnoreCase)) { wasInCol = true; break; }
            }

            // Prepare mutated clone first; commit to binding ONLY after render succeeds
            LayoutSnapshot lay = b.CurrentLayout.Clone();

            // Remove from all axes first
            lay.RowDimensions.RemoveAll(delegate(string x) { return string.Equals(x, canonicalKey, StringComparison.OrdinalIgnoreCase); });
            lay.ColDimensions.RemoveAll(delegate(string x) { return string.Equals(x, canonicalKey, StringComparison.OrdinalIgnoreCase); });
            lay.Measures.RemoveAll(delegate(SelectedMeasureItem m) { return string.Equals(m.FieldKey, canonicalKey, StringComparison.OrdinalIgnoreCase); });

            // Custom calculated measures only belong in MEASURE (reorder) or FREE (delete), never as Row/Col dimensions
            if (existingMeasure != null && existingMeasure.IsCustomCalc && axis != "FREE")
            {
                axis = "MEASURE";
            }

            if (axis == "CROSSTAB")
            {
                lay.IsDetailMode = false;
                if (existingMeasure != null || (col != null && col.Role == FieldSemanticRole.Measure))
                {
                    axis = "MEASURE";
                }
                else if (wasInRow && lay.RowDimensions.Count >= 1 && lay.ColDimensions.Count == 0)
                {
                    axis = "COL";
                }
                else if (!wasInRow && !wasInCol && lay.RowDimensions.Count >= 1 && lay.ColDimensions.Count == 0)
                {
                    axis = "COL";
                }
                else if (wasInCol)
                {
                    axis = "COL";
                }
                else
                {
                    axis = "ROW";
                }
            }

            if (axis == "ROW")
            {
                if (b.IsPassiveDetailBinding) lay.IsDetailMode = false;
                int idx = (insertIndex >= 0 && insertIndex <= lay.RowDimensions.Count) ? insertIndex : lay.RowDimensions.Count;
                lay.RowDimensions.Insert(idx, canonicalKey);
            }
            else if (axis == "COL")
            {
                // Moving/dragging into Column Dimension ALWAYS activates Crosstab analysis!
                lay.IsDetailMode = false;
                int idx = (insertIndex >= 0 && insertIndex <= lay.ColDimensions.Count) ? insertIndex : lay.ColDimensions.Count;
                lay.ColDimensions.Insert(idx, canonicalKey);
            }
            else if (axis == "MEASURE")
            {
                lay.IsDetailMode = false;
                SelectedMeasureItem mi = existingMeasure;
                if (mi == null && col != null)
                {
                    AggKind defAgg = col.Role == FieldSemanticRole.Measure
                        ? (col.IsPercent ? AggKind.AVG : AggKind.SUM)
                        : AggKind.COUNT;
                    mi = new SelectedMeasureItem
                    {
                        FieldKey = col.Key,
                        Label = col.DisplayName,
                        Aggregation = defAgg
                    };
                }
                if (mi == null) return "ERR:UNKNOWN_FIELD:" + canonicalKey;
                int idx = (insertIndex >= 0 && insertIndex <= lay.Measures.Count) ? insertIndex : lay.Measures.Count;
                lay.Measures.Insert(idx, mi);
            }
            // else axis == "FREE": removed from Rows/Cols/Measures back to Free Fields!

            RecordUndoSnapshot(axis == "FREE" ? "移除维度/度量字段" : "拖拽/调整维度与指标布局");
            b.CurrentLayout = lay;
            RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, false);
            return string.Format("OK:Field={0}|Target={1}|Mode={2}", canonicalKey, axis, lay.IsDetailMode ? "Detail" : "Crosstab");
        }

        public void ActionReorderDimension(bool isRowAxis, int idx, int delta)
        {
            SheetReportBinding b = GetActiveBinding();
            if (b == null) return;
            List<string> list = isRowAxis ? b.CurrentLayout.RowDimensions : b.CurrentLayout.ColDimensions;
            int targetIdx = idx + delta;
            if (idx < 0 || idx >= list.Count || targetIdx < 0 || targetIdx >= list.Count) return;
            RecordUndoSnapshot("调整维度顺序");
            string item = list[idx];
            list.RemoveAt(idx);
            list.Insert(targetIdx, item);
            RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, false);
        }

        public void ActionChangeMeasureAggregation(string fieldKey, AggKind agg)
        {
            SheetReportBinding b = GetActiveBinding();
            if (b == null) return;
            RecordUndoSnapshot("修改度量聚合方式");
            for (int i = 0; i < b.CurrentLayout.Measures.Count; i++)
            {
                if (string.Equals(b.CurrentLayout.Measures[i].FieldKey, fieldKey, StringComparison.OrdinalIgnoreCase))
                {
                    b.CurrentLayout.Measures[i].Aggregation = agg;
                }
            }
            RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, false);
        }

        public void ActionUpdateDisplayFlags(bool grandTotal, bool rowTotal, bool totalsTop, bool compactRows)
        {
            SheetReportBinding b = GetActiveBinding();
            if (b == null) return;
            RecordUndoSnapshot("更新显示开关");
            b.CurrentLayout.ShowGrandTotalRow = grandTotal;
            b.CurrentLayout.ShowRowTotalCol = rowTotal;
            b.CurrentLayout.TotalsAtTop = totalsTop;
            b.CurrentLayout.CompactHierarchyInRows = compactRows;
            RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, false);
        }

        public void ActionSetTheme(ReportThemeStyle theme)
        {
            SheetReportBinding b = EnsureBoundOrAutoInsert();
            if (b == null) return;
            RecordUndoSnapshot("切换报表主题样式");
            b.CurrentLayout.Theme = theme;
            RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, false);
        }

        private SheetReportBinding EnsureBoundOrAutoInsert()
        {
            SheetReportBinding b = GetActiveBinding();
            if (b != null) return b;
            InsertBuiltinSalesBudgetReport();
            return GetActiveBinding();
        }

        private Excel.Worksheet FindOrCreateAnalysisSheet(Excel.Workbook wb, string preferredName)
        {
            foreach (Excel.Worksheet ws in wb.Worksheets)
            {
                if (string.Equals(ws.Name, preferredName, StringComparison.OrdinalIgnoreCase))
                    return ws;
            }
            Excel.Worksheet added = (Excel.Worksheet)wb.Worksheets.Add(Type.Missing, wb.Worksheets[wb.Worksheets.Count], Type.Missing, Type.Missing);
            try { added.Name = preferredName; } catch { }
            return added;
        }

        private static string TruncateName(string s, int maxLen)
        {
            string clean = (s ?? "Sheet").Replace(":", "_").Replace("\\", "_").Replace("/", "_").Replace("?", "_").Replace("*", "_").Replace("[", "_").Replace("]", "_");
            return clean.Length > maxLen ? clean.Substring(0, maxLen) : clean;
        }

        #endregion

        #region Core Business Operations Exposed via ICoreEngineBridge

        public string InsertBuiltinSalesBudgetReport()
        {
            Excel.Worksheet ws = EnsureActiveWorkbookAndSheet();
            RecordUndoSnapshot("插入内置预算模型", false);
            AnalysisDataset ds = DataProvidersAndGovernance.BuildEnterpriseSalesBudgetDataset();
            BindDatasetToSheet(ws, ds);
            Log("SUCCESS", "插入数据源", "已载入《" + ds.Name + "》到工作表 [" + ws.Name + "]。");
            return ws.Name;
        }

        public string CreateAndGovernMessyDemoSheet()
        {
            Excel.Worksheet baseWs = EnsureActiveWorkbookAndSheet();
            RecordUndoSnapshot("生成脏数据清洗演示", false);
            Excel.Workbook wb = (Excel.Workbook)baseWs.Parent;
            Excel.Worksheet messyWs = DataProvidersAndGovernance.CreateDemoMessyRawSheetInWorkbook(wb);
            AnalysisDataset cleaned = DataProvidersAndGovernance.AnalyzeAndCleanExcelRange(
                messyWs.UsedRange, messyWs.Name, new LocalExcelCleanConfig()
            );
            Excel.Worksheet outWs = FindOrCreateAnalysisSheet(wb, "数棱分析_清洗透视");
            ((Excel._Worksheet)outWs).Activate();
            BindDatasetToSheet(outWs, cleaned);
            Log("SUCCESS", "脏数据清洗演示", string.Join("；", cleaned.GovernanceLogs.ToArray()));
            return outWs.Name;
        }

        public string SwapAxesActiveReport()
        {
            SheetReportBinding b = EnsureBoundOrAutoInsert();
            if (b == null) return "NO_BINDING";
            RecordUndoSnapshot("交换行列维度");
            List<string> tmp = new List<string>(b.CurrentLayout.RowDimensions);
            b.CurrentLayout.RowDimensions = new List<string>(b.CurrentLayout.ColDimensions);
            b.CurrentLayout.ColDimensions = tmp;
            RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, false);
            Log("INFO", "交换行列", "已互换行维度与列维度。");
            return "OK";
        }

        public string UndoActiveReport()
        {
            Excel.Workbook wb = SafeActiveWorkbook();
            if (wb == null) return "EMPTY";
            WorkbookSession sess = GetSessionForWorkbook(wb);
            UniversalWorkbookState prev = sess.UndoMgr.PopUndoAndPushRedoForWorkbook(_excelApp, wb, sess.Key, sess.BindingsBySheet, _commentsMap);
            if (prev == null)
            {
                Log("INFO", "回退提示", "当前已无更早的操作步骤可供回退。");
                return "EMPTY";
            }
            RestoreUniversalState(sess, wb, prev);
            Log("SUCCESS", "回退上一步", "已成功回退操作：【" + prev.ActionDescription + "】（剩余可回退 " + sess.UndoMgr.UndoCount + " 步）。");
            return "OK";
        }

        public string RedoActiveReport()
        {
            Excel.Workbook wb = SafeActiveWorkbook();
            if (wb == null) return "EMPTY";
            WorkbookSession sess = GetSessionForWorkbook(wb);
            UniversalWorkbookState next = sess.UndoMgr.PopRedoAndPushUndoForWorkbook(_excelApp, wb, sess.Key, sess.BindingsBySheet, _commentsMap);
            if (next == null)
            {
                Log("INFO", "重做提示", "当前没有已回退的操作可供重做。");
                return "EMPTY";
            }
            RestoreUniversalState(sess, wb, next);
            Log("SUCCESS", "重做下一步", "已重做操作：【" + next.ActionDescription + "】。");
            return "OK";
        }

        public string ExpandHierarchyActiveReport()
        {
            SheetReportBinding b = EnsureBoundOrAutoInsert();
            if (b == null) return "NO_BINDING";
            AnalysisDataset ds = GetDataset(b.DatasetId);
            if (ds == null) return "NO_DS";

            string childToAdd = null;
            for (int i = b.CurrentLayout.RowDimensions.Count - 1; i >= 0; i--)
            {
                DataColumnDef cd = ds.FindColumn(b.CurrentLayout.RowDimensions[i]);
                if (cd != null && !string.IsNullOrEmpty(cd.ChildHierarchyKey) && !b.CurrentLayout.RowDimensions.Contains(cd.ChildHierarchyKey))
                {
                    childToAdd = cd.ChildHierarchyKey;
                    break;
                }
            }
            if (string.IsNullOrEmpty(childToAdd))
            {
                for (int i = 0; i < ds.Columns.Count; i++)
                {
                    DataColumnDef cd = ds.Columns[i];
                    if (cd.Role == FieldSemanticRole.Dimension &&
                        !b.CurrentLayout.RowDimensions.Contains(cd.Key) &&
                        !b.CurrentLayout.ColDimensions.Contains(cd.Key))
                    {
                        childToAdd = cd.Key;
                        break;
                    }
                }
            }
            if (!string.IsNullOrEmpty(childToAdd))
            {
                RecordUndoSnapshot("展开下级层次 " + childToAdd);
                b.CurrentLayout.RowDimensions.Add(childToAdd);
                RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, false);
                Log("INFO", "层次展开", "已在行维度展开下级层次：" + childToAdd);
                return childToAdd;
            }
            return "MAX_DEPTH";
        }

        public string CollapseHierarchyActiveReport()
        {
            SheetReportBinding b = GetActiveBinding();
            if (b == null || b.CurrentLayout.RowDimensions.Count <= 1) return "MIN_DEPTH";
            RecordUndoSnapshot("折叠末级维度");
            string removed = b.CurrentLayout.RowDimensions[b.CurrentLayout.RowDimensions.Count - 1];
            b.CurrentLayout.RowDimensions.RemoveAt(b.CurrentLayout.RowDimensions.Count - 1);
            RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, false);
            Log("INFO", "层次折叠", "已折叠收起末级维度：" + removed);
            return removed;
        }

        public string AddVarianceCalculationColumn()
        {
            SheetReportBinding b = EnsureBoundOrAutoInsert();
            if (b == null) return "NO_BINDING";
            AnalysisDataset ds = GetDataset(b.DatasetId);
            List<DataColumnDef> mCols = new List<DataColumnDef>();
            for (int i = 0; i < ds.Columns.Count; i++)
            {
                if (ds.Columns[i].Role == FieldSemanticRole.Measure) mCols.Add(ds.Columns[i]);
            }
            if (mCols.Count < 2) return "NEED_TWO_MEASURES";

            RecordUndoSnapshot("添加预实差额计算列");
            CustomCalculatedMeasure calc = new CustomCalculatedMeasure
            {
                Id = "calc_var_" + DateTime.Now.Ticks,
                Name = mCols[0].DisplayName + "-" + mCols[1].DisplayName + "差额",
                LeftMeasureKey = mCols[0].Key,
                RightMeasureKey = mCols[1].Key,
                Operator = CalcOperator.Subtract
            };
            b.CurrentLayout.Measures.Add(new SelectedMeasureItem
            {
                FieldKey = calc.Id,
                Label = calc.Name,
                Aggregation = AggKind.SUM,
                IsCustomCalc = true,
                CustomCalc = calc
            });
            RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, false);
            Log("SUCCESS", "计算", "已添加预实差额计算列：" + calc.Name);
            return calc.Name;
        }

        public string AddSemanticCommentAtCell(string addressA1, string text)
        {
            SheetReportBinding b = EnsureBoundOrAutoInsert();
            if (b == null) return "NO_BINDING";
            RecordUndoSnapshot("添加语义批注");
            CellSemanticMeta meta;
            b.RenderedCellsByA1.TryGetValue(addressA1, out meta);
            string semKey = (meta != null && !string.IsNullOrEmpty(meta.SemanticIntersectionKey))
                ? meta.SemanticIntersectionKey
                : (b.DatasetId + "|CELL|" + addressA1);

            SemanticCommentEntry entry = new SemanticCommentEntry
            {
                SemanticKey = semKey,
                DatasetId = b.DatasetId,
                RowKey = meta != null ? meta.RowTupleKey : "",
                ColKey = meta != null ? meta.ColTupleKey : "",
                MeasureKey = meta != null ? meta.MeasureKey : "",
                Author = Environment.UserName,
                UpdatedAt = DateTime.Now.ToString("yyyy-MM-dd HH:mm"),
                Text = text
            };
            _commentsMap[semKey] = entry;
            RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, true);
            Log("SUCCESS", "新建批注", "已在业务坐标 [" + semKey + "] 添加语义跟随批注。");
            return semKey;
        }

        public string SaveAllComments()
        {
            SheetReportBinding b = GetActiveBinding();
            if (b != null && _excelApp != null && _excelApp.ActiveSheet != null)
            {
                Excel.Worksheet ws = (Excel.Worksheet)_excelApp.ActiveSheet;
                foreach (KeyValuePair<string, CellSemanticMeta> kv in b.RenderedCellsByA1)
                {
                    if (kv.Value.IsSystemLogicTooltip) continue;
                    if (kv.Value.CellRole == RenderedCellRole.RowDimHeader ||
                        kv.Value.CellRole == RenderedCellRole.ColDimHeader ||
                        kv.Value.CellRole == RenderedCellRole.ColMember ||
                        kv.Value.CellRole == RenderedCellRole.MeasureHeader)
                        continue;
                    if (string.IsNullOrEmpty(kv.Value.SemanticIntersectionKey)) continue;
                    Excel.Range c = ws.Range[kv.Key];
                    if (c.Comment != null && !_commentsMap.ContainsKey(kv.Value.SemanticIntersectionKey))
                    {
                        _commentsMap[kv.Value.SemanticIntersectionKey] = new SemanticCommentEntry
                        {
                            SemanticKey = kv.Value.SemanticIntersectionKey,
                            DatasetId = b.DatasetId,
                            Author = Environment.UserName,
                            UpdatedAt = DateTime.Now.ToString("yyyy-MM-dd HH:mm"),
                            Text = c.Comment.Text(Type.Missing, Type.Missing, Type.Missing)
                        };
                    }
                }
            }
            PersistenceStore.SaveComments(_commentsMap);
            Log("SUCCESS", "保存注释", string.Format("已持久化保存 {0} 条业务语义批注。", _commentsMap.Count));
            return _commentsMap.Count.ToString();
        }

        public string EnablePlanningChangeMode(bool enable)
        {
            SheetReportBinding b = EnsureBoundOrAutoInsert();
            if (b == null) return "NO_BINDING";
            RecordUndoSnapshot(enable ? "进入计划录入模式" : "切换只读显示模式");
            b.PlanningEditMode = enable;
            RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, true);
            Log("INFO", "计划模式", enable ? "已进入【更改/计划输入就绪】模式，可直接修改明细或总计执行分摊。" : "已切换回【只读显示】模式。");
            return enable ? "EDIT" : "DISPLAY";
        }

        public string ToggleLockAtCell(string addressA1)
        {
            SheetReportBinding b = EnsureBoundOrAutoInsert();
            if (b == null) return "NO_BINDING";
            CellSemanticMeta meta;
            if (!b.RenderedCellsByA1.TryGetValue(addressA1, out meta) || string.IsNullOrEmpty(meta.SemanticIntersectionKey))
                return "NOT_DATA_CELL";

            RecordUndoSnapshot("锁定/解锁单元格 " + addressA1);
            bool lockedNow;
            if (b.LockedSemanticKeys.Contains(meta.SemanticIntersectionKey))
            {
                b.LockedSemanticKeys.Remove(meta.SemanticIntersectionKey);
                lockedNow = false;
            }
            else
            {
                b.LockedSemanticKeys.Add(meta.SemanticIntersectionKey);
                lockedNow = true;
            }
            RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, true);
            Log("INFO", "锁定单元", (lockedNow ? "已锁定单元格 " : "已解锁单元格 ") + addressA1);
            return lockedNow ? "LOCKED" : "UNLOCKED";
        }

        public string RecalculatePlanningOnActiveSheet()
        {
            SheetReportBinding b = GetActiveBinding();
            if (b == null) return "NO_BINDING";
            RecordUndoSnapshot("计划分摊重算");
            AnalysisDataset ds = GetDataset(b.DatasetId);
            Excel.Worksheet ws = (Excel.Worksheet)_excelApp.ActiveSheet;
            string summary = OlapAndPlanningEngine.CaptureAndRecalculateSheetEdits(ws, ds, b);
            RefreshBindingIfAllowed(ws, b, true);
            Log("SUCCESS", "计划重算", summary);
            return summary;
        }

        public string SavePlanningDataOnActiveSheet()
        {
            SheetReportBinding b = GetActiveBinding();
            if (b == null) return "NO_BINDING";
            if (b.WorkStatus == WorkStatusState.Approved)
                return "LOCKED_BY_WORK_STATUS";

            RecordUndoSnapshot("保存计划回写数据");
            AnalysisDataset ds = GetDataset(b.DatasetId);
            Excel.Worksheet ws = (Excel.Worksheet)_excelApp.ActiveSheet;
            OlapAndPlanningEngine.CaptureAndRecalculateSheetEdits(ws, ds, b);

            int committed = 0;
            foreach (KeyValuePair<string, double> kv in b.UnsavedPlanningDeltaBySemanticKey)
            {
                double prev = 0;
                b.SavedPlanningDeltaBySemanticKey.TryGetValue(kv.Key, out prev);
                b.SavedPlanningDeltaBySemanticKey[kv.Key] = prev + kv.Value;
                committed++;
            }
            b.UnsavedPlanningDeltaBySemanticKey.Clear();
            PersistenceStore.PersistPlanningDeltas(b.DatasetId, b.SavedPlanningDeltaBySemanticKey);
            RefreshBindingIfAllowed(ws, b, true);
            Log("SUCCESS", "保存计划数据", string.Format("已成功回写提交 {0} 处预算调整至本地计划库。", committed));
            return "SAVED:" + committed;
        }

        public string SetWorkStatusOnActiveSheet(string statusName)
        {
            SheetReportBinding b = EnsureBoundOrAutoInsert();
            if (b == null) return "NO_BINDING";
            RecordUndoSnapshot("切换工作状态为 " + statusName);
            if (string.Equals(statusName, "Approved", StringComparison.OrdinalIgnoreCase))
            {
                b.WorkStatus = WorkStatusState.Approved;
                b.PlanningEditMode = false;
            }
            else if (string.Equals(statusName, "Submitted", StringComparison.OrdinalIgnoreCase))
            {
                b.WorkStatus = WorkStatusState.Submitted;
            }
            else
            {
                b.WorkStatus = WorkStatusState.Draft;
            }
            RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, true);
            Log("INFO", "工作状态", "当前报表工作状态已更新为：" + b.WorkStatus);
            return b.WorkStatus.ToString();
        }

        #endregion

        #region Cross-Sheet & AI Office Operations (Tab 3 + TaskPane + COM API)

        public void ActionShowCrossSheetLookup()
        {
            EnsureActiveWorkbookAndSheet();
            AiOfficeAndCrossSheetEngine.ShowCrossSheetLookupDialog(_excelApp.ActiveWorkbook);
        }

        public void ActionShowMergeSheetsWizard()
        {
            EnsureActiveWorkbookAndSheet();
            bool bindOlap;
            Excel.Worksheet mergedWs = AiOfficeAndCrossSheetEngine.ShowMultiSheetMergeDialog(_excelApp.ActiveWorkbook, out bindOlap);
            if (mergedWs != null && bindOlap)
            {
                try
                {
                    AnalysisDataset ds = DataProvidersAndGovernance.AnalyzeAndCleanExcelRange(
                        mergedWs.UsedRange, mergedWs.Name, new LocalExcelCleanConfig()
                    );
                    Excel.Worksheet outWs = FindOrCreateAnalysisSheet((Excel.Workbook)mergedWs.Parent, "数棱透视_跨表总表");
                    ((Excel._Worksheet)outWs).Activate();
                    BindDatasetToSheet(outWs, ds);
                }
                catch { }
            }
        }

        public void ActionShowReconcileWizard()
        {
            EnsureActiveWorkbookAndSheet();
            AiOfficeAndCrossSheetEngine.ShowReconcileDialog(_excelApp.ActiveWorkbook);
        }

        public void ActionShowAiFormulaDialog()
        {
            EnsureActiveWorkbookAndSheet();
            AiOfficeAndCrossSheetEngine.ShowAiFormulaDialog(_excelApp.ActiveWorkbook);
        }

        public void ActionExplainActiveFormula()
        {
            EnsureActiveWorkbookAndSheet();
            Excel.Range sel = _excelApp.Selection as Excel.Range;
            string exp = AiOfficeAndCrossSheetEngine.ExplainFormulaInCell(_excelApp.ActiveWorkbook, sel != null ? (Excel.Range)sel.Cells[1, 1] : null);
            if (_taskPaneControl != null) _taskPaneControl.UpdateHoverLogicText(exp);
            MessageBox.Show(exp, "大岩AI · 公式逻辑解读", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        public void ActionDiagnoseErrorsInteractive()
        {
            EnsureActiveWorkbookAndSheet();
            string scan = DiagnoseAndFixSheetFormulaErrors(false);
            if (scan.StartsWith("FOUND=0|"))
            {
                MessageBox.Show("全工作簿所有公式运行健康，未检测到 #N/A、#DIV/0!、#VALUE!、#REF! 等异常单元格！", "大岩AI · 公式健康体检", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            if (MessageBox.Show("检测到公式报错：\r\n" + scan + "\r\n\r\n是否立即为所有报错公式自动包裹 IFERROR 容错修复？",
                "大岩AI · 公式报错诊断与一键修复", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) == DialogResult.Yes)
            {
                string fixedRes = DiagnoseAndFixSheetFormulaErrors(true);
                MessageBox.Show("一键修复完成：\r\n" + fixedRes, "大岩AI", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }

        public void ActionSmartCleanInteractive()
        {
            Excel.Worksheet ws = EnsureActiveWorkbookAndSheet();
            string res = AiOfficeAndCrossSheetEngine.OneClickSmartCleanActiveSheet(ws);
            Log("SUCCESS", "AI智能清洗", res);
            MessageBox.Show(res, "大岩AI · 一键智能清洗", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        public void ActionShowExtractColDialog()
        {
            Excel.Worksheet ws = EnsureActiveWorkbookAndSheet();
            AiOfficeAndCrossSheetEngine.ShowExtractColumnDialog(ws);
        }

        public void ActionDetectOutliersInteractive()
        {
            Excel.Worksheet ws = EnsureActiveWorkbookAndSheet();
            string res = AiOfficeAndCrossSheetEngine.DetectAndHighlightOutliersOnActiveSheet(ws);
            Log("SUCCESS", "AI异常检测", res);
            MessageBox.Show(res, "大岩AI · 异常波动检测", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        public void ActionInsertSmartChart()
        {
            Excel.Worksheet ws = EnsureActiveWorkbookAndSheet();
            string res = AiOfficeAndCrossSheetEngine.InsertSmartChartOnActiveSheet(ws);
            Log("SUCCESS", "AI智能图表", res);
        }

        public string GenerateCrossSheetDemoWorkbook()
        {
            string res = AiOfficeAndCrossSheetEngine.GenerateCrossSheetDemoWorkbook(_excelApp);
            ShowAndSyncTaskPaneForAnalysis();
            Log("SUCCESS", "跨Sheet演练包", "已创建订单流水、标准价目表、华东与华南分部月报共 4 张联动工作表。");
            return res;
        }

        public string ExecuteCrossSheetLookup(string targetSheet, string targetKeyHeader, string sourceSheet, string sourceKeyHeader, string returnHeadersCsv, bool asFormula)
        {
            EnsureActiveWorkbookAndSheet();
            string res = AiOfficeAndCrossSheetEngine.ExecuteCrossSheetLookup(
                _excelApp.ActiveWorkbook, targetSheet, targetKeyHeader, sourceSheet, sourceKeyHeader, returnHeadersCsv, asFormula
            );
            ShowAndSyncTaskPaneForAnalysis();
            Log("SUCCESS", "跨表智能匹配", res);
            return res;
        }

        public string ConsolidateMultipleSheets(string sheetNamesCsv, string outputSheetName, bool bindOlap)
        {
            EnsureActiveWorkbookAndSheet();
            Excel.Workbook wb = _excelApp.ActiveWorkbook;
            string[] parts = (sheetNamesCsv ?? "").Split(new char[] { ',', '，', ';' }, StringSplitOptions.RemoveEmptyEntries);
            List<string> names = new List<string>();
            for (int i = 0; i < parts.Length; i++) names.Add(parts[i].Trim());

            Excel.Worksheet mergedWs;
            string res = AiOfficeAndCrossSheetEngine.ConsolidateMultipleSheets(wb, names, outputSheetName, out mergedWs);
            if (mergedWs != null && bindOlap)
            {
                AnalysisDataset ds = DataProvidersAndGovernance.AnalyzeAndCleanExcelRange(
                    mergedWs.UsedRange, mergedWs.Name, new LocalExcelCleanConfig()
                );
                Excel.Worksheet outWs = FindOrCreateAnalysisSheet(wb, "数棱透视_" + TruncateName(mergedWs.Name, 12));
                ((Excel._Worksheet)outWs).Activate();
                BindDatasetToSheet(outWs, ds);
                ShowAndSyncTaskPaneForAnalysis();
                res += "|OlapSheet=" + outWs.Name;
            }
            else
            {
                ShowAndSyncTaskPaneForAnalysis();
            }
            Log("SUCCESS", "多Sheet合并", res);
            return res;
        }

        public string ReconcileTwoSheets(string sheetAName, string sheetBName, string keyHeader, string compareMeasureHeader)
        {
            EnsureActiveWorkbookAndSheet();
            string res = AiOfficeAndCrossSheetEngine.ReconcileTwoSheets(
                _excelApp.ActiveWorkbook, sheetAName, sheetBName, keyHeader, compareMeasureHeader
            );
            ShowAndSyncTaskPaneForAnalysis();
            Log("SUCCESS", "双Sheet对账", res);
            return res;
        }

        public string GenerateAiFormulaFromPrompt(string naturalPrompt, string targetCellA1, bool fillDownColumn)
        {
            EnsureActiveWorkbookAndSheet();
            string res = AiOfficeAndCrossSheetEngine.ApplyAiFormulaToWorksheet(
                _excelApp.ActiveWorkbook, naturalPrompt, targetCellA1, fillDownColumn
            );
            NotifyActiveSheetDataChanged();
            Log("SUCCESS", "AI公式生成", res);
            return res;
        }

        public string DiagnoseAndFixSheetFormulaErrors(bool autoWrapIfError)
        {
            EnsureActiveWorkbookAndSheet();
            string res = AiOfficeAndCrossSheetEngine.DiagnoseAndFixFormulaErrors(_excelApp.ActiveWorkbook, autoWrapIfError);
            Log("INFO", "公式报错诊断", res);
            return res;
        }

        public string GenerateAiExecutiveInsightDashboard()
        {
            EnsureActiveWorkbookAndSheet();
            string res = AiOfficeAndCrossSheetEngine.GenerateAiExecutiveInsightDashboard(_excelApp.ActiveWorkbook);
            Log("SUCCESS", "AI经营洞察", res);
            return res;
        }

        public string BroadcastActiveFiltersToAllSheets()
        {
            SheetReportBinding activeB = GetActiveBinding();
            if (activeB == null || _excelApp == null || _excelApp.ActiveWorkbook == null)
                return "NO_ACTIVE_BINDING";

            RecordUndoSnapshot("跨Sheet同步筛选条件");
            Excel.Workbook wb = _excelApp.ActiveWorkbook;
            int syncedCount = 0;
            foreach (Excel.Worksheet ws in wb.Worksheets)
            {
                SheetReportBinding targetB = GetBindingForWorksheet(ws);
                if (targetB == null || targetB.IsPassiveDetailBinding || ReferenceEquals(targetB, activeB)) continue;

                targetB.CurrentLayout.Prompts = activeB.CurrentLayout.Prompts.Clone();

                AnalysisDataset targetDs = GetDataset(targetB.DatasetId);
                if (targetDs != null)
                {
                    foreach (KeyValuePair<string, HashSet<string>> kv in activeB.CurrentLayout.AllowedMembersByField)
                    {
                        if (targetDs.FindColumn(kv.Key) != null)
                            targetB.CurrentLayout.AllowedMembersByField[kv.Key] = new HashSet<string>(kv.Value, StringComparer.OrdinalIgnoreCase);
                    }
                    foreach (KeyValuePair<string, HashSet<string>> kv in activeB.CurrentLayout.ExcludedMembersByField)
                    {
                        if (targetDs.FindColumn(kv.Key) != null)
                            targetB.CurrentLayout.ExcludedMembersByField[kv.Key] = new HashSet<string>(kv.Value, StringComparer.OrdinalIgnoreCase);
                    }
                }
                RefreshBindingIfAllowed(ws, targetB, true);
                syncedCount++;
            }
            Log("SUCCESS", "跨Sheet同步筛选", string.Format("已将当前表筛选与提示变量联动同步至工作簿内其余 {0} 张数棱报表。", syncedCount));
            return "SYNCED:" + syncedCount;
        }

        public string GenerateWorkbookTocSheet()
        {
            EnsureActiveWorkbookAndSheet();
            string res = AiOfficeAndCrossSheetEngine.GenerateWorkbookTocSheet(_excelApp.ActiveWorkbook, _bindingsBySheet);
            Log("SUCCESS", "全工作簿目录", res);
            return res;
        }

        public string ExecuteAiCopilotPrompt(string userPrompt)
        {
            EnsureActiveWorkbookAndSheet();
            AiLlmConfig cfg = AiOfficeAndCrossSheetEngine.LoadLlmConfig();
            string p = (userPrompt ?? "").Trim();
            // When online LLM is enabled, route MySQL or rich Excel natural-language operations directly to GeminiExcelMysqlAgent
            // while keeping fast deterministic local compiler for pure offline/formula-only calls if API is disabled.
            bool looksLikeOfflinePureFormula =
                p.IndexOf("乘以") >= 0 || p.IndexOf("除以") >= 0 ||
                (p.StartsWith("如果") && p.IndexOf("显示") >= 0 && p.IndexOf("颜色") < 0 && p.IndexOf("字体") < 0);
            if (cfg.Enabled && !string.IsNullOrEmpty(cfg.ApiKey) && !looksLikeOfflinePureFormula)
            {
                string agentRes = GeminiExcelMysqlAgent.RunAgentTurn(this, _excelApp, _bindingsBySheet, p);
                Log("SUCCESS", "AI智能体", agentRes);
                return "✓ " + agentRes;
            }
            string res = AiOfficeAndCrossSheetEngine.RouteCopilotPrompt(_excelApp, _bindingsBySheet, userPrompt);
            if (p.IndexOf("演练") >= 0 || p.IndexOf("示例") >= 0 || p.IndexOf("合并") >= 0 || p.IndexOf("洞察") >= 0)
            {
                ShowAndSyncTaskPaneForAnalysis();
            }
            else
            {
                NotifyActiveSheetDataChanged();
            }
            Log("SUCCESS", "大岩AI助手", res);
            return res;
        }

        public void ActionOpenAiAgentWorkspace()
        {
            EnsureActiveWorkbookAndSheet();
            GeminiExcelMysqlAgent.ShowAiAgentWorkspaceDialog(this, _excelApp, _bindingsBySheet, 0, null);
        }

        public void ActionOpenSqlStepDebugger(string initialSql)
        {
            EnsureActiveWorkbookAndSheet();
            GeminiExcelMysqlAgent.ShowAiAgentWorkspaceDialog(this, _excelApp, _bindingsBySheet, 1, initialSql);
        }

        public string OpenSqlDebuggerWithSql(string initialSql)
        {
            ActionOpenSqlStepDebugger(initialSql ?? "");
            return "OK:SQL_DEBUGGER_OPENED";
        }

        public string AnalyzeSqlCheckpointsJson(string sql)
        {
            return SqlStepExecutionService.AnalyzeSqlCheckpointsJson(sql ?? "");
        }

        public string ExecuteSqlAtPositionJson(string sql, int caretOffset, string engineMode, string targetDbOrPath, int maxRows)
        {
            EnsureActiveWorkbookAndSheet();
            return SqlStepExecutionService.ExecuteSqlAtPositionJson(_excelApp, sql ?? "", caretOffset, engineMode, targetDbOrPath, maxRows);
        }

        public string TestAiApiConnection()
        {
            AiLlmConfig cfg = AiOfficeAndCrossSheetEngine.LoadLlmConfig();
            string res = GeminiExcelMysqlAgent.TestLlmConnection(cfg);
            Log("INFO", "API连通测试", res);
            return res;
        }

        public string RunAiAgentTask(string userInstruction)
        {
            EnsureActiveWorkbookAndSheet();
            string res = GeminiExcelMysqlAgent.RunAgentTurn(this, _excelApp, _bindingsBySheet, userInstruction);
            Log("SUCCESS", "Gemini智能体", res);
            return res;
        }

        public string KeepSelectedMemberAtCell(string addressA1, bool removeDimFromAxis)
        {
            SheetReportBinding b = EnsureBoundOrAutoInsert();
            if (b == null) return "NO_BINDING";
            CellSemanticMeta meta = null;
            if (!string.IsNullOrEmpty(addressA1)) b.RenderedCellsByA1.TryGetValue(addressA1.Trim().ToUpperInvariant(), out meta);
            if (meta == null) meta = GetSelectedCellMeta(b);
            return ApplyKeepOnMeta(b, meta, removeDimFromAxis);
        }

        public string ExcludeSelectedMemberAtCell(string addressA1)
        {
            SheetReportBinding b = EnsureBoundOrAutoInsert();
            if (b == null) return "NO_BINDING";
            CellSemanticMeta meta = null;
            if (!string.IsNullOrEmpty(addressA1)) b.RenderedCellsByA1.TryGetValue(addressA1.Trim().ToUpperInvariant(), out meta);
            if (meta == null) meta = GetSelectedCellMeta(b);
            return ApplyExcludeOnMeta(b, meta);
        }

        public string RemoveFilterForDimension(string dimKeyOrCellA1)
        {
            SheetReportBinding b = GetActiveBinding();
            if (b == null) return "NO_BINDING";
            string targetDim = (dimKeyOrCellA1 ?? "").Trim();
            CellSemanticMeta cellMeta;
            if (b.RenderedCellsByA1.TryGetValue(targetDim.ToUpperInvariant(), out cellMeta) && cellMeta != null)
            {
                if (!string.IsNullOrEmpty(cellMeta.DimensionKey)) targetDim = cellMeta.DimensionKey;
                else if (cellMeta.DimensionFilterContext.Count > 0)
                {
                    foreach (KeyValuePair<string, string> kv in cellMeta.DimensionFilterContext) { targetDim = kv.Key; break; }
                }
            }
            if (string.IsNullOrEmpty(targetDim))
            {
                ActionClearSelectedDimensionFilter();
                return "CLEARED_SELECTED";
            }
            ActionClearFieldFilter(targetDim);
            Log("INFO", "移除维度过滤", "已移除维度 [" + targetDim + "] 的保留/排除过滤。");
            return "CLEARED:" + targetDim;
        }

        public string ClearAllFiltersAndConditions()
        {
            SheetReportBinding b = GetActiveBinding();
            if (b == null) return "NO_BINDING";
            RecordUndoSnapshot("清除全部过滤与条件");
            b.CurrentLayout.AllowedMembersByField.Clear();
            b.CurrentLayout.ExcludedMembersByField.Clear();
            b.CurrentLayout.MeasureFilter = null;
            RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, false);
            Log("INFO", "清除全部过滤", "已清空全部保留/排除成员过滤与度量条件。");
            return "CLEARED_ALL";
        }

        public string BackToInitialState()
        {
            SheetReportBinding b = GetActiveBinding();
            if (b == null) return "NO_BINDING";
            AnalysisDataset ds = GetDataset(b.DatasetId);
            if (ds == null) return "NO_DS";
            RecordUndoSnapshot("恢复初始状态");
            b.CurrentLayout = b.InitialLayout != null
                ? b.InitialLayout.Clone()
                : OlapAndPlanningEngine.BuildSmartInitialLayout(ds);
            RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, true);
            Log("SUCCESS", "恢复初始状态", "已一键清除全部中间切片、排除、条件、排序、零值抑制与预警高亮，恢复初始默认报表。");
            return "RESET_TO_START";
        }

        public string SetZeroSuppression(string mode)
        {
            SheetReportBinding b = EnsureBoundOrAutoInsert();
            if (b == null) return "NO_BINDING";
            RecordUndoSnapshot("调整零值抑制");
            string m = (mode ?? "NONE").Trim().ToUpperInvariant();
            if (m == "ROWS_AND_COLS" || m == "BOTH") b.CurrentLayout.SuppressZeros = ZeroSuppressionMode.RowsAndCols;
            else if (m == "ROWS" || m == "ROWSONLY") b.CurrentLayout.SuppressZeros = ZeroSuppressionMode.RowsOnly;
            else b.CurrentLayout.SuppressZeros = ZeroSuppressionMode.None;
            RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, false);
            Log("INFO", "零值抑制", "零值抑制模式已更新为：" + b.CurrentLayout.SuppressZeros);
            return "ZERO_SUPPRESS:" + b.CurrentLayout.SuppressZeros;
        }

        public string ApplyConditionTopN(int topN, bool isBottom)
        {
            SheetReportBinding b = EnsureBoundOrAutoInsert();
            if (b == null) return "NO_BINDING";
            RecordUndoSnapshot(topN <= 0 ? "取消排名条件" : "启用排名条件");
            if (topN <= 0)
            {
                b.CurrentLayout.MeasureFilter = null;
                RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, false);
                return "CONDITION_CLEARED";
            }
            string mKey = b.CurrentLayout.Measures.Count > 0 ? b.CurrentLayout.Measures[0].FieldKey : "";
            b.CurrentLayout.MeasureFilter = new MeasureFilterRule
            {
                MeasureKey = mKey,
                Operator = isBottom ? MeasureFilterOp.BottomN : MeasureFilterOp.TopN,
                Value = topN
            };
            RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, false);
            Log("INFO", "排名条件过滤", string.Format("已激活 {0} {1} 排名条件过滤。", isBottom ? "Bottom" : "Top", topN));
            return string.Format("CONDITION:{0}:{1}", isBottom ? "BottomN" : "TopN", topN);
        }

        public string ApplyAlertRule(double badBelow, double goodAbove, bool enable)
        {
            SheetReportBinding b = EnsureBoundOrAutoInsert();
            if (b == null) return "NO_BINDING";
            RecordUndoSnapshot(enable ? "启用红绿灯阈值预警" : "停用红绿灯阈值预警");
            if (!enable)
            {
                b.CurrentLayout.ExceptionRule = null;
                RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, false);
                Log("INFO", "停用预警高亮", "已清除红绿灯阈值预警高亮，恢复标准表格配色。");
                return "EXCEPTION_CLEARED";
            }
            b.CurrentLayout.ExceptionRule = new AlertThresholdRule
            {
                Enabled = true,
                Name = "红绿灯阈值预警",
                MeasureKey = "",
                BadBelowValue = badBelow,
                GoodAboveValue = goodAbove
            };
            RefreshBindingIfAllowed((Excel.Worksheet)_excelApp.ActiveSheet, b, false);
            Log("INFO", "启用预警高亮", string.Format("已激活红绿灯阈值预警（红≤{0:N0} / 绿≥{1:N0}）。", badBelow, goodAbove));
            return string.Format("EXCEPTION_ON:{0}:{1}", badBelow, goodAbove);
        }

        #endregion
    }
}
