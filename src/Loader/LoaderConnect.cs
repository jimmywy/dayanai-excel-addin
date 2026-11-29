using System;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Extensibility;
using Microsoft.Office.Core;
using Excel = Microsoft.Office.Interop.Excel;

namespace DataPrism.ExcelAddin
{
    [ComVisible(true)]
    [Guid("5D2A9B7E-41C8-4E63-9A15-7C3F8B2E6D41")]
    [ProgId("DataPrism.TaskPaneControl")]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    public class TaskPaneHostShell : UserControl
    {
        private readonly int _creatorThreadId;
        private readonly System.Threading.SynchronizationContext _syncCtx;
        private Panel _lockedNoticePanel;
        private Label _lblLockReason;
        private Action _onOpenLicenseModal;
        public Action OnVisibleEnsureMounted;

        public TaskPaneHostShell()
        {
            _creatorThreadId = System.Threading.Thread.CurrentThread.ManagedThreadId;
            _syncCtx = System.Threading.SynchronizationContext.Current;
            this.BackColor = Color.FromArgb(248, 250, 252);
            this.Font = new Font("Microsoft YaHei UI", 9f);
            BuildLockedFallbackPlaceholder();
        }

        public bool IsOnCreatorThread
        {
            get { return System.Threading.Thread.CurrentThread.ManagedThreadId == _creatorThreadId; }
        }

        public void ExecuteOnCreatorThread(Action action)
        {
            if (action == null) return;
            if (IsOnCreatorThread)
            {
                action();
                return;
            }
            if (this.IsHandleCreated)
            {
                try { this.Invoke(action); } catch { }
                return;
            }
            if (_syncCtx != null)
            {
                try { _syncCtx.Send(delegate { action(); }, null); } catch { }
            }
        }

        protected override void OnVisibleChanged(EventArgs e)
        {
            base.OnVisibleChanged(e);
            if (this.Visible && IsOnCreatorThread && OnVisibleEnsureMounted != null)
            {
                OnVisibleEnsureMounted();
            }
        }

        private void BuildLockedFallbackPlaceholder()
        {
            _lockedNoticePanel = new Panel { Dock = DockStyle.Fill, Padding = new Padding(16) };
            _lblLockReason = new Label
            {
                Text = "数棱智析多维设计面板正在初始化，请稍候...",
                Dock = DockStyle.Top,
                Height = 60,
                ForeColor = Color.FromArgb(24, 90, 189),
                Font = new Font("Microsoft YaHei UI", 9f, FontStyle.Bold)
            };
            _lockedNoticePanel.Controls.Add(_lblLockReason);
            this.Controls.Add(_lockedNoticePanel);
        }

        public void ShowLockedState(string reason, Action openModal)
        {
            _onOpenLicenseModal = openModal;
            this.Controls.Clear();
            if (!string.IsNullOrEmpty(reason))
            {
                _lblLockReason.Text = reason;
            }
            this.Controls.Add(_lockedNoticePanel);
        }
    }

    [ComVisible(true)]
    [Guid("8F4E2D1A-9C3B-47E5-A6D2-1B8E7C9F3A52")]
    [ProgId("DataPrism.ExcelAddin")]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    public class Connect : IDTExtensibility2, IRibbonExtensibility, ICustomTaskPaneConsumer, IDataPrismAutomation
    {
        private Excel.Application _excelApp;
        private IRibbonUI _ribbon;
        private ICTPFactory _ctpFactory;
        private CustomTaskPane _taskPane;
        private TaskPaneHostShell _taskPaneShell;
        private readonly System.Collections.Generic.Dictionary<int, CustomTaskPane> _panesByHwnd = new System.Collections.Generic.Dictionary<int, CustomTaskPane>();
        private readonly System.Collections.Generic.Dictionary<int, TaskPaneHostShell> _shellsByHwnd = new System.Collections.Generic.Dictionary<int, TaskPaneHostShell>();
        private ICoreEngineBridge _coreBridge;

        #region IDTExtensibility2

        public void OnConnection(object application, ext_ConnectMode connectMode, object addInInst, ref Array custom)
        {
            try
            {
                _excelApp = application as Excel.Application;
                COMAddIn comAddIn = addInInst as COMAddIn;
                if (comAddIn != null)
                {
                    comAddIn.Object = this;
                }
                EnsureCoreInitialized();
            }
            catch { }
        }

        public void OnDisconnection(ext_DisconnectMode removeMode, ref Array custom)
        {
            if (_coreBridge != null)
            {
                try { _coreBridge.ShutdownHost(); } catch { }
                _coreBridge = null;
            }
        }

        public void OnAddInsUpdate(ref Array custom) { }
        public void OnStartupComplete(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) { }

        #endregion

        #region Direct Unencrypted Core Engine Initialization

        private bool EnsureCoreInitialized()
        {
            if (_coreBridge == null)
            {
                _coreBridge = new CoreEngineController();
                _coreBridge.InitializeHost(_excelApp, _ribbon);
                if (_taskPaneShell != null)
                {
                    _taskPaneShell.ExecuteOnCreatorThread(delegate
                    {
                        _coreBridge.MountTaskPaneUI(_taskPaneShell, 0);
                    });
                }
            }
            return _coreBridge != null;
        }

        #endregion

        #region ICustomTaskPaneConsumer

        public void CTPFactoryAvailable(ICTPFactory CTPFactoryInst)
        {
            _ctpFactory = CTPFactoryInst;
            EnsureTaskPaneShellCreated(false);
        }

        private void EnsureTaskPaneShellCreated(bool makeVisible)
        {
            EnsureTaskPaneForActiveWindow(makeVisible, -1);
        }

        private void EnsureTaskPaneForActiveWindow(bool makeVisible, int selectTabIndex)
        {
            if (_ctpFactory == null) return;

            int hwndKey = 0;
            object parentWindowArg = Type.Missing;
            try
            {
                if (_excelApp != null && _excelApp.ActiveWindow != null)
                {
                    Excel.Window aw = _excelApp.ActiveWindow;
                    hwndKey = aw.Hwnd;
                    parentWindowArg = aw;
                }
            }
            catch { hwndKey = 0; parentWindowArg = Type.Missing; }

            CustomTaskPane pane = null;
            TaskPaneHostShell shell = null;
            if (_panesByHwnd.TryGetValue(hwndKey, out pane) && pane != null)
            {
                try
                {
                    bool probe = pane.Visible;
                    _shellsByHwnd.TryGetValue(hwndKey, out shell);
                }
                catch
                {
                    _panesByHwnd.Remove(hwndKey);
                    _shellsByHwnd.Remove(hwndKey);
                    pane = null;
                    shell = null;
                }
            }

            if (pane == null)
            {
                try
                {
                    pane = _ctpFactory.CreateCTP("DataPrism.TaskPaneControl", "数棱智析 · 多维设计面板", parentWindowArg);
                    pane.DockPosition = MsoCTPDockPosition.msoCTPDockPositionRight;
                    pane.Width = 365;
                    shell = pane.ContentControl as TaskPaneHostShell;
                    TaskPaneHostShell capturedShell = shell;
                    if (capturedShell != null)
                    {
                        capturedShell.OnVisibleEnsureMounted = delegate
                        {
                            if (_coreBridge != null) _coreBridge.MountTaskPaneUI(capturedShell, 0);
                        };
                    }

                    if (_coreBridge != null && shell != null)
                    {
                        _coreBridge.MountTaskPaneUI(shell, selectTabIndex >= 0 ? selectTabIndex : 0);
                    }
                    else if (shell != null)
                    {
                        EnsureCoreInitialized();
                        if (_coreBridge != null)
                        {
                            _coreBridge.MountTaskPaneUI(shell, selectTabIndex >= 0 ? selectTabIndex : 0);
                        }
                    }

                    _panesByHwnd[hwndKey] = pane;
                    if (shell != null) _shellsByHwnd[hwndKey] = shell;
                }
                catch { }
            }

            if (pane != null)
            {
                _taskPane = pane;
                _taskPaneShell = shell;
                if (makeVisible)
                {
                    try { pane.Visible = true; } catch { }
                }
                if (_coreBridge != null && shell != null && selectTabIndex >= 0)
                {
                    TaskPaneHostShell targetShell = shell;
                    int tabIdx = selectTabIndex;
                    targetShell.ExecuteOnCreatorThread(delegate
                    {
                        _coreBridge.MountTaskPaneUI(targetShell, tabIdx);
                    });
                }
            }
        }

        #endregion

        #region IRibbonExtensibility

        public string GetCustomUI(string ribbonID)
        {
            return @"<customUI xmlns=""http://schemas.microsoft.com/office/2009/07/customui"" onLoad=""OnRibbonLoad"">
  <ribbon>
    <tabs>
      <tab id=""tabDataPrismAnalysis"" label=""数棱智析"">
        <group id=""grpDataSource"" label=""数据源"">
          <menu id=""mnuInsertDs"" label=""插入数据源"" size=""large"" getImage=""GetRibbonIcon"">
            <button id=""btnDsBuiltin"" label=""插入企业经营与全面预算模型 (内置三级层级)"" imageMso=""DatabaseInsert"" onAction=""OnRibbonBtn"" />
            <button id=""btnDsCleanCurrent"" label=""智能识别并清洗当前打开的 Excel 工作表"" imageMso=""TableExcelSpreadsheetInsert"" onAction=""OnRibbonBtn"" />
            <button id=""btnDsPickAnySheet"" label=""跨Sheet选取工作簿内任意工作表清洗透视..."" imageMso=""SheetInsert"" onAction=""OnRibbonBtn"" />
            <button id=""btnDsDemoMessy"" label=""生成脏格式原始台账示例表并一键清洗透视"" imageMso=""SpreadsheetFromWeb"" onAction=""OnRibbonBtn"" />
            <button id=""btnDsCsvFile"" label=""导入本地 CSV / Excel 台账文件 (.csv / .xlsx)..."" imageMso=""ImportTextFile"" onAction=""OnRibbonBtn"" />
            <menuSeparator id=""sepDs1"" />
            <button id=""btnDsMysql"" label=""连接 MySQL 实时数据库表 / 视图..."" imageMso=""DatabasePermissionsMenu"" onAction=""OnRibbonBtn"" />
            <menuSeparator id=""sepDs2"" />
            <button id=""btnDsUnbind"" label=""移除当前工作表数据源绑定"" imageMso=""Delete"" onAction=""OnRibbonBtn"" />
          </menu>
          <splitButton id=""sbtnRefreshAll"" size=""large"">
            <button id=""btnRefreshMain"" label=""全部刷新"" getImage=""GetRibbonIcon"" onAction=""OnRibbonBtn"" />
            <menu id=""mnuRefreshSub"">
              <button id=""btnRefreshAllSub"" label=""刷新工作簿全部数据源 (Refresh All)"" onAction=""OnRibbonBtn"" />
              <button id=""btnRefreshActive"" label=""仅刷新当前工作表数据源"" onAction=""OnRibbonBtn"" />
              <button id=""btnResetDs"" label=""重置为初始默认布局 (Reset Data Source)"" onAction=""OnRibbonBtn"" />
            </menu>
          </splitButton>
        </group>

        <group id=""grpActions"" label=""回退与恢复"">
          <button id=""btnUndo1"" label=""回退上一步"" size=""large"" getImage=""GetRibbonIcon"" onAction=""OnRibbonBtn"" screentip=""回退上一步操作（支持筛选、钻取、主题、计划、批注、公式、清洗及新建表全量回退）"" />
          <button id=""btnRedo1"" label=""重做下一步"" getImage=""GetRibbonIcon"" onAction=""OnRibbonBtn"" screentip=""重做刚回退的操作步骤"" />
          <button id=""btnResetStart1"" label=""恢复初始状态"" size=""large"" getImage=""GetRibbonIcon"" onAction=""OnRibbonBtn"" screentip=""一键清除当前表全部临时过滤、排除、条件、预警与钻取，恢复初始默认报表"" />
          <button id=""btnMessages"" label=""消息日志"" getImage=""GetRibbonIcon"" onAction=""OnRibbonBtn"" />
          <button id=""btnQueryProps"" label=""报表属性"" getImage=""GetRibbonIcon"" onAction=""OnRibbonBtn"" screentip=""查看当前数据源维度、指标聚合及筛选技术属性"" />
        </group>

        <group id=""grpDataAnalysis"" label=""多维导航与分析"">
          <menu id=""mnuPrompts"" label=""提示"" size=""large"" getImage=""GetRibbonIcon"">
            <button id=""btnOpenPrompts"" label=""打开参数变量提示与变体窗口..."" onAction=""OnRibbonBtn"" />
            <button id=""btnClearPrompts"" label=""↺ 取消/重置全部提示变量为默认"" onAction=""OnRibbonBtn"" />
          </menu>
          <menu id=""mnuFilter"" label=""过滤与条件"" size=""large"" getImage=""GetRibbonIcon"">
            <button id=""btnFilterMember"" label=""按成员勾选过滤..."" onAction=""OnRibbonBtn"" />
            <button id=""btnKeepSelected"" label=""仅保留当前成员·留驻行列轴"" onAction=""OnRibbonBtn"" />
            <button id=""btnKeepAndRemoveAxis"" label=""按当前成员背景切片·移出轴并展开下级"" onAction=""OnRibbonBtn"" />
            <button id=""btnExcludeSelected"" label=""排除当前选中单元格成员"" onAction=""OnRibbonBtn"" />
            <button id=""btnClearCurrentDimFilter"" label=""↺ 取消当前选中维度的保留/排除过滤"" onAction=""OnRibbonBtn"" />
            <menuSeparator id=""sepFlt1"" />
            <button id=""btnCondTop5"" label=""排名条件：仅显示 Top 5 头部成员"" onAction=""OnRibbonBtn"" />
            <button id=""btnCondBottom5"" label=""排名条件：仅显示 Bottom 5 末位成员"" onAction=""OnRibbonBtn"" />
            <button id=""btnFilterMeasure"" label=""自定义数值/排名条件过滤..."" onAction=""OnRibbonBtn"" />
            <button id=""btnClearMeasureCondition"" label=""↺ 停用/取消度量条件过滤"" onAction=""OnRibbonBtn"" />
            <menuSeparator id=""sepFlt2"" />
            <button id=""btnClearAllFilters"" label=""↺ 清除全部成员过滤与度量条件"" onAction=""OnRibbonBtn"" />
            <menuSeparator id=""sepFlt3"" />
            <button id=""btnBroadcastFilters"" label=""将当前筛选与提示变量同步联动至全工作簿所有Sheet"" onAction=""OnRibbonBtn"" />
          </menu>
          <menu id=""mnuSort"" label=""排序"" size=""large"" getImage=""GetRibbonIcon"">
            <button id=""btnSortAsc"" label=""按当前列/维度升序排序 (A → Z / 小到大)"" onAction=""OnRibbonBtn"" />
            <button id=""btnSortDesc"" label=""按当前列/维度降序排序 (Z → A / 大到小)"" onAction=""OnRibbonBtn"" />
            <menuSeparator id=""sepSort1"" />
            <button id=""btnSortClear"" label=""↺ 取消排序：恢复默认维度成员顺序"" onAction=""OnRibbonBtn"" />
          </menu>
          <menu id=""mnuHierarchy"" label=""钻取与层次"" size=""large"" getImage=""GetRibbonIcon"">
            <button id=""btnHierExpand"" label=""向下展开下一级层次维度 (如 大区 ➔ 城市 ➔ 客户)"" onAction=""OnRibbonBtn"" />
            <button id=""btnHierCollapse"" label=""↺ 向上折叠收起末级维度"" onAction=""OnRibbonBtn"" />
            <button id=""btnRemoveCurrentDim"" label=""↺ 移除当前选中维度下钻"" onAction=""OnRibbonBtn"" />
            <menuSeparator id=""sepHier1"" />
            <button id=""btnHierCompact"" label=""切换紧凑树形合并 / 多列平铺布局 (再次点击恢复)"" onAction=""OnRibbonBtn"" />
            <button id=""btnSwapAxes"" label=""交换行与列维度 (再次点击换回)"" onAction=""OnRibbonBtn"" />
          </menu>
          <menu id=""mnuCalc"" label=""计算与预警"" size=""large"" getImage=""GetRibbonIcon"">
            <button id=""btnAddCalc"" label=""新建自定义计算度量列 (如 实际-预算 / 偏差率)..."" onAction=""OnRibbonBtn"" />
            <button id=""btnRemoveCalcCol"" label=""↺ 移除自定义计算度量列 (恢复原始指标集)"" onAction=""OnRibbonBtn"" />
            <menuSeparator id=""sepCalc1"" />
            <button id=""btnDynPct"" label=""动态计算：占列总计百分比 (% Share)"" onAction=""OnRibbonBtn"" />
            <button id=""btnDynRank"" label=""动态计算：列内降序排名 (Rank)"" onAction=""OnRibbonBtn"" />
            <button id=""btnDynRunSum"" label=""动态计算：逐行累计求和 (Cumulate)"" onAction=""OnRibbonBtn"" />
            <button id=""btnDynNorm100"" label=""动态计算：首行基准归一化 (=100 指数)"" onAction=""OnRibbonBtn"" />
            <button id=""btnDynNone"" label=""↺ 取消动态计算：恢复原始度量聚合数值"" onAction=""OnRibbonBtn"" />
            <menuSeparator id=""sepCalc2"" />
            <button id=""btnAlertRuleOn"" label=""红绿灯阈值预警：设置好/中/差三色着色..."" onAction=""OnRibbonBtn"" />
            <button id=""btnAlertRuleOff"" label=""↺ 停用/清除红绿灯阈值预警高亮"" onAction=""OnRibbonBtn"" />
          </menu>
        </group>

        <group id=""grpDisplay"" label=""显示与零值"">
          <menu id=""mnuZeroSuppress"" label=""零值抑制"" getImage=""GetRibbonIcon"">
            <button id=""btnZeroRows"" label=""抑制全零数据行"" onAction=""OnRibbonBtn"" />
            <button id=""btnZeroRowsCols"" label=""抑制全零行与全零列"" onAction=""OnRibbonBtn"" />
            <menuSeparator id=""sepZero1"" />
            <button id=""btnZeroNone"" label=""↺ 取消零值抑制：显示全部零值行列"" onAction=""OnRibbonBtn"" />
          </menu>
          <menu id=""mnuMembers"" label=""成员"" getImage=""GetRibbonIcon"">
            <button id=""btnMemText"" label=""仅显示名称文本 (Text)"" onAction=""OnRibbonBtn"" />
            <button id=""btnMemKey"" label=""仅显示业务编码 (Key)"" onAction=""OnRibbonBtn"" />
            <button id=""btnMemKeyText"" label=""编码 + 名称 (Key - Text)"" onAction=""OnRibbonBtn"" />
            <button id=""btnMemTextKey"" label=""名称 + 编码 (Text (Key))"" onAction=""OnRibbonBtn"" />
          </menu>
          <menu id=""mnuMeasures"" label=""度量"" getImage=""GetRibbonIcon"">
            <button id=""btnFmtStd2"" label=""千分位两位小数 (#,##0.00)"" onAction=""OnRibbonBtn"" />
            <button id=""btnFmtInt0"" label=""千分位整数 (#,##0)"" onAction=""OnRibbonBtn"" />
            <button id=""btnFmtCurr"" label=""人民币货币格式 (¥#,##0.00)"" onAction=""OnRibbonBtn"" />
            <menuSeparator id=""sepScale"" />
            <button id=""btnScale1"" label=""缩放因子：原始单位 (×1)"" onAction=""OnRibbonBtn"" />
            <button id=""btnScale1k"" label=""缩放因子：按千元显示 (÷1,000)"" onAction=""OnRibbonBtn"" />
            <button id=""btnScale1w"" label=""缩放因子：按万元显示 (÷10,000)"" onAction=""OnRibbonBtn"" />
          </menu>
          <menu id=""mnuTotals"" label=""汇总"" getImage=""GetRibbonIcon"">
            <button id=""btnToggleColTotal"" label=""显示 / 隐藏列总计行"" onAction=""OnRibbonBtn"" />
            <button id=""btnToggleRowTotal"" label=""显示 / 隐藏行汇总列"" onAction=""OnRibbonBtn"" />
            <menuSeparator id=""sepTotPos"" />
            <button id=""btnTotalsTop"" label=""总计行置顶显示 (Totals Above)"" onAction=""OnRibbonBtn"" />
            <button id=""btnTotalsBottom"" label=""总计行置底显示 (Totals Below)"" onAction=""OnRibbonBtn"" />
          </menu>
        </group>

        <group id=""grpComments"" label=""注释"">
          <button id=""btnSaveComments"" label=""保存注释"" size=""large"" getImage=""GetRibbonIcon"" onAction=""OnRibbonBtn"" />
          <button id=""btnNewComment"" label=""新建批注"" getImage=""GetRibbonIcon"" onAction=""OnRibbonBtn"" />
          <button id=""btnDelComment"" label=""↺ 删除当前批注"" getImage=""GetRibbonIcon"" onAction=""OnRibbonBtn"" />
          <button id=""btnClearAllComments"" label=""↺ 清空全表批注"" getImage=""GetRibbonIcon"" onAction=""OnRibbonBtn"" />
          <button id=""btnToggleComments"" label=""显示/隐藏批注"" getImage=""GetRibbonIcon"" onAction=""OnRibbonBtn"" />
        </group>

        <group id=""grpPlanning"" label=""计划"">
          <button id=""btnPlanSave"" label=""保存数据"" size=""large"" getImage=""GetRibbonIcon"" onAction=""OnRibbonBtn"" />
          <button id=""btnPlanRecalc"" label=""重新计算"" size=""large"" getImage=""GetRibbonIcon"" onAction=""OnRibbonBtn"" />
          <button id=""btnPlanLock"" label=""锁定/解锁单元"" size=""large"" getImage=""GetRibbonIcon"" onAction=""OnRibbonBtn"" />
          <menu id=""mnuWorkStatus"" label=""工作状态"" size=""large"" getImage=""GetRibbonIcon"">
            <button id=""btnWsDraft"" label=""设为：草稿编制中 (Unlocked / 允许录入)"" onAction=""OnRibbonBtn"" />
            <button id=""btnWsSubmitted"" label=""设为：已提交待审 (Submitted)"" onAction=""OnRibbonBtn"" />
            <button id=""btnWsApproved"" label=""设为：已审批锁定 (Approved / 严禁篡改)"" onAction=""OnRibbonBtn"" />
          </menu>
          <button id=""btnPlanDisplayMode"" label=""显示(只读)"" getImage=""GetRibbonIcon"" onAction=""OnRibbonBtn"" />
          <button id=""btnPlanEditMode"" label=""更改(录入)"" getImage=""GetRibbonIcon"" onAction=""OnRibbonBtn"" />
          <menu id=""mnuPlanBack"" label=""回退与解锁"" getImage=""GetRibbonIcon"">
            <button id=""btnPlanRollback"" label=""↺ 回退未保存的计划修改 (Reset Unsaved)"" onAction=""OnRibbonBtn"" />
            <button id=""btnPlanUnlockAll"" label=""↺ 一键取消当前表全部单元格锁定 (Unlock All)"" onAction=""OnRibbonBtn"" />
            <menuSeparator id=""sepPlanAdj"" />
            <button id=""btnPlanPlus10"" label=""快捷预测：当前选区未锁定指标上浮 +10%"" onAction=""OnRibbonBtn"" />
            <button id=""btnPlanMinus5"" label=""快捷预测：当前选区未锁定指标下调 -5%"" onAction=""OnRibbonBtn"" />
          </menu>
        </group>

        <group id=""grpDesignPanel"" label=""设计面板"">
          <splitButton id=""sbtnDesignPanel"" size=""large"">
            <button id=""btnTogglePanelMain"" label=""显示"" getImage=""GetRibbonIcon"" onAction=""OnRibbonBtn"" />
            <menu id=""mnuDesignPanelTabs"">
              <button id=""btnPanelShowHide"" label=""显示 / 隐藏右侧多维设计面板"" onAction=""OnRibbonBtn"" />
              <menuSeparator id=""sepPnl"" />
              <button id=""btnPanelTab0"" label=""跳转至：分析布局页签 (Analysis)"" onAction=""OnRibbonBtn"" />
              <button id=""btnPanelTab1"" label=""跳转至：显示与计划页签 (Components)"" onAction=""OnRibbonBtn"" />
              <button id=""btnPanelTab2"" label=""跳转至：数据源信息页签 (Information)"" onAction=""OnRibbonBtn"" />
              <button id=""btnPanelTab3"" label=""跳转至：大岩AI 表格助手页签 (AI Copilot)"" onAction=""OnRibbonBtn"" />
            </menu>
          </splitButton>
          <toggleButton id=""tbtnPauseRefresh"" label=""暂停刷新"" size=""large"" getImage=""GetRibbonIcon"" getPressed=""GetPauseRefreshPressed"" onAction=""OnRibbonToggle"" />
          <toggleButton id=""tbtnFieldDesc"" label=""字段描述开关"" size=""large"" getImage=""GetRibbonIcon"" getPressed=""GetFieldDescPressed"" onAction=""OnRibbonToggle"" screentip=""一键开启或关闭全部字段描述（关闭后右侧悬停气泡、底部取值逻辑预览与表头SQL提示全部隐藏）"" />
        </group>
      </tab>

      <tab id=""tabDataPrismDesign"" label=""数棱设计"">
        <group id=""grpDesignUndo"" label=""回退与恢复"">
          <button id=""btnUndo2"" label=""回退上一步"" size=""large"" getImage=""GetRibbonIcon"" onAction=""OnRibbonBtn"" screentip=""回退上一步操作（主题切换、视图切换、冻结窗格、明细穿透、静态副本及所有分析步骤均可回退）"" />
          <button id=""btnRedo2"" label=""重做下一步"" getImage=""GetRibbonIcon"" onAction=""OnRibbonBtn"" screentip=""重做刚回退的操作步骤"" />
          <button id=""btnResetStart2"" label=""恢复初始状态"" size=""large"" getImage=""GetRibbonIcon"" onAction=""OnRibbonBtn"" screentip=""一键恢复当前报表到初始默认状态"" />
        </group>
        <group id=""grpDesignInsert"" label=""视图穿透与关联跳转"">
          <button id=""btnDesDrill"" label=""下钻底层明细"" size=""large"" getImage=""GetRibbonIcon"" onAction=""OnRibbonBtn"" screentip=""根据当前选中单元格维度切片，生成底层明细工作表（点回退上一步可自动撤回）"" />
          <button id=""btnDesSwitchMode"" label=""切换交叉/明细视图"" size=""large"" getImage=""GetRibbonIcon"" onAction=""OnRibbonBtn"" />
          <menu id=""mnuReportJump"" label=""报表关联跳转"" size=""large"" getImage=""GetRibbonIcon"">
            <button id=""btnGotoDetail"" label=""穿透生成当前单元格上下文底层明细表"" onAction=""OnRibbonBtn"" />
            <button id=""btnGotoToc"" label=""跳转至全工作簿目录导航总览页"" onAction=""OnRibbonBtn"" />
          </menu>
          <button id=""btnDesFilterBlock"" label=""切换表头筛选摘要栏"" size=""large"" getImage=""GetRibbonIcon"" onAction=""OnRibbonBtn"" screentip=""显示或隐藏表头第 2 行实时筛选与条件状态提示栏"" />
        </group>
        <group id=""grpDesignTheme"" label=""报表主题与窗格控制"">
          <button id=""btnThemeBlue"" label=""经典商务蓝"" size=""large"" getImage=""GetRibbonIcon"" onAction=""OnRibbonBtn"" />
          <button id=""btnThemeGreen"" label=""翡翠绿财务"" size=""large"" getImage=""GetRibbonIcon"" onAction=""OnRibbonBtn"" />
          <button id=""btnThemeGray"" label=""极简审计灰"" size=""large"" getImage=""GetRibbonIcon"" onAction=""OnRibbonBtn"" />
          <button id=""btnFreezeHeader"" label=""冻结标题窗格"" size=""large"" getImage=""GetRibbonIcon"" onAction=""OnRibbonBtn"" />
          <button id=""btnUnfreezeHeader"" label=""↺ 取消冻结窗格"" getImage=""GetRibbonIcon"" onAction=""OnRibbonBtn"" />
        </group>
        <group id=""grpDesignExport"" label=""静态快照与独立副本"">
          <button id=""btnStaticSnapshot"" label=""生成静态汇报工作表副本"" size=""large"" getImage=""GetRibbonIcon"" onAction=""OnRibbonBtn"" />
          <button id=""btnStaticExport"" label=""导出独立静态工作簿 / PDF"" size=""large"" getImage=""GetRibbonIcon"" onAction=""OnRibbonBtn"" screentip=""将当前报表冻结为纯静态值后单独导出为可外发的 .xlsx 或 .pdf 文件"" />
        </group>
      </tab>

      <tab id=""tabDataPrismAiOffice"" label=""大岩AI"">
        <group id=""grpAiUndo"" label=""回退与恢复"">
          <button id=""btnUndo3"" label=""回退上一步"" size=""large"" getImage=""GetRibbonIcon"" onAction=""OnRibbonBtn"" screentip=""回退上一步 AI 操作（跨表匹配、自然语言公式与生成的新工作表均可一键回退）"" />
          <button id=""btnRedo3"" label=""重做下一步"" getImage=""GetRibbonIcon"" onAction=""OnRibbonBtn"" screentip=""重做刚回退的 AI 操作"" />
        </group>
        <group id=""grpAiCopilot"" label=""AI 智能体与 API 连接"">
          <button id=""btnAiAgentDialog"" label=""AI Agent 对话框"" size=""large"" getImage=""GetRibbonIcon"" onAction=""OnRibbonBtn"" screentip=""打开独立 Gemini AI Agent 智能体对话工作台，实时操作当前 Excel 多表数据与 MySQL 数据库"" />
          <button id=""btnSqlStepDebug"" label=""SQL 逐位核对台"" size=""large"" getImage=""GetRibbonIcon"" onAction=""OnRibbonBtn"" screentip=""基于 AI 对话框的 SQL 逐计算位置数据核对台：点击或定位 SQL 任意 CTE/JOIN/WHERE/计算列位置，直接查出截止该位置的数据结果用于对账"" />
          <button id=""btnAiConfigDirect"" label=""API 连接设置"" size=""large"" getImage=""GetRibbonIcon"" onAction=""OnRibbonBtn"" screentip=""设置 Gemini / 大模型 API Key、接入端点、云项目编号、网络代理、自动容灾切换及 MySQL 数据库连接参数"" />
          <button id=""btnAiAssistant"" label=""右侧AI侧栏"" size=""large"" getImage=""GetRibbonIcon"" onAction=""OnRibbonBtn"" screentip=""展开右侧停靠的大岩AI助手面板"" />
          <menu id=""mnuAiStarter"" label=""演练数据"" getImage=""GetRibbonIcon"">
            <button id=""btnAiGenCrossDemo"" label=""一键生成跨Sheet多表实战演练包 (订单表+价目表+分部月报)"" onAction=""OnRibbonBtn"" />
          </menu>
        </group>

        <group id=""grpAiFormula"" label=""AI 公式大师"">
          <button id=""btnAiNlFormula"" label=""自然语言写公式"" size=""large"" getImage=""GetRibbonIcon"" onAction=""OnRibbonBtn"" screentip=""输入中文需求自动编写跨表匹配、SUMIFS、IF阶梯提成等公式并批量填充"" />
          <button id=""btnAiExplainFormula"" label=""公式逻辑解读"" getImage=""GetRibbonIcon"" onAction=""OnRibbonBtn"" screentip=""逐层拆解当前选中单元格公式及跨Sheet引用含义"" />
          <button id=""btnAiDiagnoseErrors"" label=""公式报错诊断"" getImage=""GetRibbonIcon"" onAction=""OnRibbonBtn"" screentip=""扫描 #N/A、#DIV/0!、#VALUE!、#REF! 错误原因并支持一键修复"" />
        </group>

        <group id=""grpCrossSheet"" label=""跨Sheet多表协同"">
          <button id=""btnCsSmartLookup"" label=""跨表智能匹配"" size=""large"" getImage=""GetRibbonIcon"" onAction=""OnRibbonBtn"" screentip=""免写复杂 VLOOKUP/XLOOKUP，按关联键从其他 Sheet 拉取多列字段并生成公式"" />
          <button id=""btnCsMergeSheets"" label=""多Sheet合并总表"" size=""large"" getImage=""GetRibbonIcon"" onAction=""OnRibbonBtn"" screentip=""将多张分部/月度工作表按列名智能对齐合并为总表（自动去重手工合计行并附来源Sheet列）"" />
          <menu id=""mnuCsTools"" label=""跨表核对与总览"" size=""large"" getImage=""GetRibbonIcon"">
            <button id=""btnCsReconcile"" label=""双Sheet差异对账核对 (自动比对金额差额与漏单)..."" onAction=""OnRibbonBtn"" />
            <button id=""btnCsSyncAll"" label=""跨Sheet同步：将当前筛选与提示变量联动应用至全部报表"" onAction=""OnRibbonBtn"" />
            <menuSeparator id=""sepCsNav"" />
            <button id=""btnCsWorkbookToc"" label=""生成全工作簿目录总览与一键跳转导航页"" onAction=""OnRibbonBtn"" />
          </menu>
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>";
        }

        public void OnRibbonLoad(IRibbonUI ribbonUI)
        {
            _ribbon = ribbonUI;
            EnsureCoreInitialized();
            if (_coreBridge != null) _coreBridge.SetRibbon(ribbonUI);
        }

        public Bitmap GetRibbonIcon(IRibbonControl control)
        {
            EnsureCoreInitialized();
            if (_coreBridge != null)
            {
                return _coreBridge.GetRibbonIcon(control.Id);
            }
            return new Bitmap(64, 64);
        }

        public bool GetPauseRefreshPressed(IRibbonControl control)
        {
            if (_coreBridge != null) return _coreBridge.GetPauseRefreshPressed();
            return false;
        }

        public bool GetFieldDescPressed(IRibbonControl control)
        {
            if (_coreBridge != null) return _coreBridge.GetFieldDescriptionsEnabled();
            return true;
        }

        public void OnRibbonBtn(IRibbonControl control)
        {
            if (!EnsureCoreInitialized()) return;

            if (control.Id == "btnTogglePanelMain" || control.Id == "btnPanelShowHide")
            {
                EnsureTaskPaneForActiveWindow(false, -1);
                if (_taskPane != null) _taskPane.Visible = !_taskPane.Visible;
                return;
            }
            if (control.Id == "btnPanelTab0" || control.Id == "btnPanelTab1" || control.Id == "btnPanelTab2" || control.Id == "btnPanelTab3" || control.Id == "btnAiAssistant")
            {
                int idx = control.Id == "btnPanelTab1" ? 1 : (control.Id == "btnPanelTab2" ? 2 : ((control.Id == "btnPanelTab3" || control.Id == "btnAiAssistant") ? 3 : 0));
                EnsureTaskPaneForActiveWindow(true, idx);
                return;
            }

            // Auto-show docked TaskPane on data source & AI table import actions
            if (control.Id == "btnDsBuiltin" || control.Id == "btnDsCleanCurrent" || control.Id == "btnDsPickAnySheet" || control.Id == "btnDsDemoMessy" || control.Id == "btnDsCsvFile" || control.Id == "btnDsMysql" || control.Id == "btnAiGenCrossDemo")
            {
                _coreBridge.DispatchRibbonAction(control.Id, false, false);
                EnsureTaskPaneForActiveWindow(true, 0);
                return;
            }

            _coreBridge.DispatchRibbonAction(control.Id, false, false);
        }

        public void OnRibbonToggle(IRibbonControl control, bool pressed)
        {
            if (!EnsureCoreInitialized())
            {
                if (_ribbon != null) _ribbon.InvalidateControl(control.Id);
                return;
            }
            _coreBridge.DispatchRibbonAction(control.Id, pressed, true);
        }

        #endregion

        #region IDataPrismAutomation (Direct Unencrypted COM API)

        public string GetMachineFingerprintId()
        {
            return "UNENCRYPTED";
        }

        public string GetLicenseStatusReport()
        {
            return "Valid|免加密直装版（已移除加密与授权限制）|99999.0";
        }

        public string ActivateMonthlyKey(string licenseKey)
        {
            EnsureCoreInitialized();
            return "ACTIVATED:UNENCRYPTED:免加密直装版无需授权秘钥";
        }

        private string GuardedExec(Func<ICoreEngineBridge, string> fn)
        {
            if (!EnsureCoreInitialized() || _coreBridge == null)
            {
                return "ERR:CORE_NOT_INITIALIZED";
            }
            return fn(_coreBridge);
        }

        public string GetHealthSummary()
        {
            return GuardedExec(delegate(ICoreEngineBridge b)
            {
                return string.Format("{0}|TaskPaneCreated={1}|License=Unencrypted",
                    b.GetCoreHealthSummary(), _taskPane != null);
            });
        }

        public string InsertBuiltinSalesBudgetReport() { return GuardedExec(delegate(ICoreEngineBridge b) { return b.InsertBuiltinSalesBudgetReport(); }); }
        public string CreateAndGovernMessyDemoSheet() { return GuardedExec(delegate(ICoreEngineBridge b) { return b.CreateAndGovernMessyDemoSheet(); }); }
        public string ImportExternalFileToReport(string filePath) { return GuardedExec(delegate(ICoreEngineBridge b) { return b.ImportExternalFileToReport(filePath); }); }
        public string SwapAxesActiveReport() { return GuardedExec(delegate(ICoreEngineBridge b) { return b.SwapAxesActiveReport(); }); }
        public string UndoActiveReport() { return GuardedExec(delegate(ICoreEngineBridge b) { return b.UndoActiveReport(); }); }
        public string RedoActiveReport() { return GuardedExec(delegate(ICoreEngineBridge b) { return b.RedoActiveReport(); }); }
        public string ExpandHierarchyActiveReport() { return GuardedExec(delegate(ICoreEngineBridge b) { return b.ExpandHierarchyActiveReport(); }); }
        public string CollapseHierarchyActiveReport() { return GuardedExec(delegate(ICoreEngineBridge b) { return b.CollapseHierarchyActiveReport(); }); }
        public string AddVarianceCalculationColumn() { return GuardedExec(delegate(ICoreEngineBridge b) { return b.AddVarianceCalculationColumn(); }); }
        public string AddSemanticCommentAtCell(string addressA1, string text) { return GuardedExec(delegate(ICoreEngineBridge b) { return b.AddSemanticCommentAtCell(addressA1, text); }); }
        public string SaveAllComments() { return GuardedExec(delegate(ICoreEngineBridge b) { return b.SaveAllComments(); }); }
        public string EnablePlanningChangeMode(bool enable) { return GuardedExec(delegate(ICoreEngineBridge b) { return b.EnablePlanningChangeMode(enable); }); }
        public string ToggleLockAtCell(string addressA1) { return GuardedExec(delegate(ICoreEngineBridge b) { return b.ToggleLockAtCell(addressA1); }); }
        public string RecalculatePlanningOnActiveSheet() { return GuardedExec(delegate(ICoreEngineBridge b) { return b.RecalculatePlanningOnActiveSheet(); }); }
        public string SavePlanningDataOnActiveSheet() { return GuardedExec(delegate(ICoreEngineBridge b) { return b.SavePlanningDataOnActiveSheet(); }); }
        public string SetWorkStatusOnActiveSheet(string statusName) { return GuardedExec(delegate(ICoreEngineBridge b) { return b.SetWorkStatusOnActiveSheet(statusName); }); }

        public void ToggleTaskPane(bool visible)
        {
            EnsureTaskPaneForActiveWindow(visible, visible ? 0 : -1);
            if (_taskPane != null)
            {
                try { _taskPane.Visible = visible; } catch { }
            }
        }

        public void ShowTaskPaneTab(int tabIndex)
        {
            EnsureTaskPaneForActiveWindow(true, tabIndex >= 0 ? tabIndex : 0);
            if (_taskPane != null)
            {
                try { _taskPane.Visible = true; } catch { }
            }
        }

        public bool IsTaskPaneVisible()
        {
            try
            {
                if (_excelApp != null && _excelApp.ActiveWindow != null)
                {
                    CustomTaskPane p;
                    if (_panesByHwnd.TryGetValue(_excelApp.ActiveWindow.Hwnd, out p) && p != null)
                        return p.Visible;
                }
                return _taskPane != null && _taskPane.Visible;
            }
            catch { return false; }
        }

        public bool GetFieldDescriptionsEnabled()
        {
            if (!EnsureCoreInitialized() || _coreBridge == null) return true;
            return _coreBridge.GetFieldDescriptionsEnabled();
        }

        public void SetFieldDescriptionsEnabled(bool enabled)
        {
            if (!EnsureCoreInitialized() || _coreBridge == null) return;
            _coreBridge.SetFieldDescriptionsEnabled(enabled);
        }

        public string MoveOrDropField(string fieldKey, string targetAxis, int insertIndex)
        {
            return GuardedExec(delegate(ICoreEngineBridge b) { return b.MoveOrDropField(fieldKey, targetAxis, insertIndex); });
        }

        public string GetFieldHoverExplanation(string fieldKey, bool isMeasure)
        {
            return GuardedExec(delegate(ICoreEngineBridge b) { return b.GetFieldHoverExplanation(fieldKey, isMeasure); });
        }

        public string GetCellHoverTooltipText(string addressA1)
        {
            return GuardedExec(delegate(ICoreEngineBridge b) { return b.GetCellHoverTooltipText(addressA1); });
        }

        public string GenerateCrossSheetDemoWorkbook() { return GuardedExec(delegate(ICoreEngineBridge b) { return b.GenerateCrossSheetDemoWorkbook(); }); }
        public string ExecuteCrossSheetLookup(string targetSheet, string targetKeyHeader, string sourceSheet, string sourceKeyHeader, string returnHeadersCsv, bool asFormula)
        {
            return GuardedExec(delegate(ICoreEngineBridge b) { return b.ExecuteCrossSheetLookup(targetSheet, targetKeyHeader, sourceSheet, sourceKeyHeader, returnHeadersCsv, asFormula); });
        }
        public string ConsolidateMultipleSheets(string sheetNamesCsv, string outputSheetName, bool bindOlap)
        {
            return GuardedExec(delegate(ICoreEngineBridge b) { return b.ConsolidateMultipleSheets(sheetNamesCsv, outputSheetName, bindOlap); });
        }
        public string ReconcileTwoSheets(string sheetAName, string sheetBName, string keyHeader, string compareMeasureHeader)
        {
            return GuardedExec(delegate(ICoreEngineBridge b) { return b.ReconcileTwoSheets(sheetAName, sheetBName, keyHeader, compareMeasureHeader); });
        }
        public string GenerateAiFormulaFromPrompt(string naturalPrompt, string targetCellA1, bool fillDownColumn)
        {
            return GuardedExec(delegate(ICoreEngineBridge b) { return b.GenerateAiFormulaFromPrompt(naturalPrompt, targetCellA1, fillDownColumn); });
        }
        public string DiagnoseAndFixSheetFormulaErrors(bool autoWrapIfError)
        {
            return GuardedExec(delegate(ICoreEngineBridge b) { return b.DiagnoseAndFixSheetFormulaErrors(autoWrapIfError); });
        }
        public string GenerateAiExecutiveInsightDashboard() { return GuardedExec(delegate(ICoreEngineBridge b) { return b.GenerateAiExecutiveInsightDashboard(); }); }
        public string BroadcastActiveFiltersToAllSheets() { return GuardedExec(delegate(ICoreEngineBridge b) { return b.BroadcastActiveFiltersToAllSheets(); }); }
        public string GenerateWorkbookTocSheet() { return GuardedExec(delegate(ICoreEngineBridge b) { return b.GenerateWorkbookTocSheet(); }); }
        public string ExecuteAiCopilotPrompt(string userPrompt) { return GuardedExec(delegate(ICoreEngineBridge b) { return b.ExecuteAiCopilotPrompt(userPrompt); }); }

        public string KeepSelectedMemberAtCell(string addressA1, bool removeDimFromAxis) { return GuardedExec(delegate(ICoreEngineBridge b) { return b.KeepSelectedMemberAtCell(addressA1, removeDimFromAxis); }); }
        public string ExcludeSelectedMemberAtCell(string addressA1) { return GuardedExec(delegate(ICoreEngineBridge b) { return b.ExcludeSelectedMemberAtCell(addressA1); }); }
        public string RemoveFilterForDimension(string dimKeyOrCellA1) { return GuardedExec(delegate(ICoreEngineBridge b) { return b.RemoveFilterForDimension(dimKeyOrCellA1); }); }
        public string ClearAllFiltersAndConditions() { return GuardedExec(delegate(ICoreEngineBridge b) { return b.ClearAllFiltersAndConditions(); }); }
        public string BackToInitialState() { return GuardedExec(delegate(ICoreEngineBridge b) { return b.BackToInitialState(); }); }
        public string SetZeroSuppression(string mode) { return GuardedExec(delegate(ICoreEngineBridge b) { return b.SetZeroSuppression(mode); }); }
        public string ApplyConditionTopN(int topN, bool isBottom) { return GuardedExec(delegate(ICoreEngineBridge b) { return b.ApplyConditionTopN(topN, isBottom); }); }
        public string ApplyAlertRule(double badBelow, double goodAbove, bool enable) { return GuardedExec(delegate(ICoreEngineBridge b) { return b.ApplyAlertRule(badBelow, goodAbove, enable); }); }
        public string TestAiApiConnection() { return GuardedExec(delegate(ICoreEngineBridge b) { return b.TestAiApiConnection(); }); }
        public string RunAiAgentTask(string userInstruction) { return GuardedExec(delegate(ICoreEngineBridge b) { return b.RunAiAgentTask(userInstruction); }); }
        public string GetTaskPaneFieldsSummary() { return GuardedExec(delegate(ICoreEngineBridge b) { return b.GetTaskPaneFieldsSummary(); }); }
        public string ConnectMysqlAndLoadReport(string host, int port, string user, string password, string database, string objectName)
        {
            return GuardedExec(delegate(ICoreEngineBridge b) { return b.ConnectMysqlAndLoadReport(host, port, user, password, database, objectName); });
        }
        public string ExportActiveReportToFile(string outputPath)
        {
            return GuardedExec(delegate(ICoreEngineBridge b) { return b.ExportActiveReportToFile(outputPath); });
        }
        public string AnalyzeSqlCheckpointsJson(string sql)
        {
            return GuardedExec(delegate(ICoreEngineBridge b) { return b.AnalyzeSqlCheckpointsJson(sql); });
        }
        public string ExecuteSqlAtPositionJson(string sql, int caretOffset, string engineMode, string targetDbOrPath, int maxRows)
        {
            return GuardedExec(delegate(ICoreEngineBridge b) { return b.ExecuteSqlAtPositionJson(sql, caretOffset, engineMode, targetDbOrPath, maxRows); });
        }
        public string OpenSqlDebuggerWithSql(string initialSql)
        {
            return GuardedExec(delegate(ICoreEngineBridge b) { return b.OpenSqlDebuggerWithSql(initialSql); });
        }

        #endregion
    }
}
