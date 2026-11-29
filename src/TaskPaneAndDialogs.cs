using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace DataPrism.ExcelAddin
{
    public class DataPrismTaskPaneControl : UserControl
    {
        private CoreEngineController _controller;
        private TabControl _tabs;
        private Label _lblSourceTitle;
        private RadioButton _rbCrosstab;
        private RadioButton _rbDetail;
        private ListBox _lstFree;
        private ListBox _lstRows;
        private ListBox _lstCols;
        private ListBox _lstMeasures;
        private ComboBox _cboAgg;
        private FlowLayoutPanel _pnlFilters;

        private CheckBox _chkGrandTotal;
        private CheckBox _chkRowTotal;
        private CheckBox _chkTotalsTop;
        private CheckBox _chkCompactRows;
        private ComboBox _cboScale;
        private ComboBox _cboTheme;
        private CheckBox _chkPlanningMode;

        private TextBox _txtInfoSummary;
        private GroupBox _grpHoverLogic;
        private TextBox _txtHoverLogic;
        private Button _btnToggleFieldDescHeader;
        private Button _btnToggleFieldDescBottom;
        private TextBox _txtAiPrompt;
        private TextBox _txtAiOutput;
        private readonly int _uiThreadId;
        private readonly System.Threading.SynchronizationContext _uiSyncCtx;
        private ToolTip _fieldToolTip;
        private string _lastHoverKey;
        private bool _suppressEvents;
        private ListBox _dragOriginBox;
        private int _dragOriginIdx = -1;
        private Point _dragOriginPoint;

        private class FieldItemTag
        {
            public string Key;
            public string Text;
            public override string ToString() { return Text; }
        }

        private class DragFieldPayload
        {
            public string SourceAxis;
            public string FieldKey;
            public int SourceIndex;
        }

        public DataPrismTaskPaneControl()
        {
            _uiThreadId = System.Threading.Thread.CurrentThread.ManagedThreadId;
            _uiSyncCtx = System.Threading.SynchronizationContext.Current;
            this.Font = new Font("Microsoft YaHei UI", 9f);
            this.BackColor = Color.FromArgb(248, 250, 252);
            BuildUi();
        }

        public void ApplyFieldDescriptionsVisibility(bool enabled)
        {
            if (System.Threading.Thread.CurrentThread.ManagedThreadId != _uiThreadId)
            {
                if (this.IsHandleCreated)
                {
                    try { this.BeginInvoke(new MethodInvoker(delegate { ApplyFieldDescriptionsVisibility(enabled); })); } catch { }
                }
                else if (_uiSyncCtx != null)
                {
                    try { _uiSyncCtx.Post(delegate { ApplyFieldDescriptionsVisibility(enabled); }, null); } catch { }
                }
                return;
            }

            if (_btnToggleFieldDescHeader != null)
            {
                _btnToggleFieldDescHeader.Text = enabled ? "💬描述:开" : "🚫描述:关";
                _btnToggleFieldDescHeader.BackColor = enabled ? Color.FromArgb(220, 252, 231) : Color.FromArgb(226, 232, 240);
                _btnToggleFieldDescHeader.ForeColor = enabled ? Color.FromArgb(21, 128, 61) : Color.FromArgb(71, 85, 105);
            }
            if (_btnToggleFieldDescBottom != null)
            {
                _btnToggleFieldDescBottom.Text = enabled
                    ? "👁 字段描述开关：已开启（点击关闭全部悬停弹窗与说明）"
                    : "🚫 字段描述开关：已关闭（所有描述均不显示，点击开启）";
                _btnToggleFieldDescBottom.BackColor = enabled ? Color.FromArgb(220, 252, 231) : Color.FromArgb(241, 245, 249);
                _btnToggleFieldDescBottom.ForeColor = enabled ? Color.FromArgb(21, 128, 61) : Color.FromArgb(71, 85, 105);
            }

            _lastHoverKey = null;
            if (!enabled)
            {
                if (_fieldToolTip != null)
                {
                    _fieldToolTip.RemoveAll();
                    _fieldToolTip.Active = false;
                }
                if (_grpHoverLogic != null) _grpHoverLogic.Visible = false;
                if (_txtHoverLogic != null) _txtHoverLogic.Text = "";
            }
            else
            {
                if (_fieldToolTip != null) _fieldToolTip.Active = true;
                if (_grpHoverLogic != null) _grpHoverLogic.Visible = true;
            }
        }

        public void UpdateHoverLogicText(string text)
        {
            if (_controller != null && !_controller.GetFieldDescriptionsEnabled()) return;
            if (_txtHoverLogic == null || string.IsNullOrEmpty(text)) return;
            if (System.Threading.Thread.CurrentThread.ManagedThreadId != _uiThreadId)
            {
                if (this.IsHandleCreated)
                {
                    try { this.BeginInvoke(new MethodInvoker(delegate { UpdateHoverLogicText(text); })); } catch { }
                }
                else if (_uiSyncCtx != null)
                {
                    try { _uiSyncCtx.Post(delegate { UpdateHoverLogicText(text); }, null); } catch { }
                }
                return;
            }
            _txtHoverLogic.Text = text;
        }

        public void AttachController(CoreEngineController controller)
        {
            _controller = controller;
            ApplyFieldDescriptionsVisibility(_controller != null ? _controller.GetFieldDescriptionsEnabled() : true);
            RefreshFromBinding();
        }

        public void SelectTabIndex(int idx)
        {
            if (_tabs != null && idx >= 0 && idx < _tabs.TabPages.Count)
            {
                _tabs.SelectedIndex = idx;
            }
        }

        private void BuildUi()
        {
            Panel topHeader = new Panel
            {
                Dock = DockStyle.Top,
                Height = 36,
                BackColor = Color.FromArgb(24, 90, 189),
                Padding = new Padding(8, 6, 8, 6)
            };
            Label hdrTitle = new Label
            {
                Text = "数棱智析 · 设计面板",
                ForeColor = Color.White,
                Font = new Font("Microsoft YaHei UI", 9.2f, FontStyle.Bold),
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleLeft
            };
            _btnToggleFieldDescHeader = new Button
            {
                Text = "💬描述:开",
                Dock = DockStyle.Right,
                Width = 68,
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.FromArgb(220, 252, 231),
                ForeColor = Color.FromArgb(21, 128, 61),
                Font = new Font("Microsoft YaHei UI", 7.8f, FontStyle.Bold)
            };
            _btnToggleFieldDescHeader.FlatAppearance.BorderColor = Color.FromArgb(134, 239, 172);
            _btnToggleFieldDescHeader.Click += delegate
            {
                if (_controller != null)
                {
                    _controller.SetFieldDescriptionsEnabled(!_controller.GetFieldDescriptionsEnabled());
                }
            };

            Button btnHdrRedo = new Button
            {
                Text = "↷重做",
                Dock = DockStyle.Right,
                Width = 48,
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.FromArgb(37, 99, 235),
                ForeColor = Color.White,
                Font = new Font("Microsoft YaHei UI", 7.8f)
            };
            btnHdrRedo.FlatAppearance.BorderColor = Color.FromArgb(147, 197, 253);
            btnHdrRedo.Click += delegate { if (_controller != null) _controller.RedoActiveReport(); };

            Button btnHdrUndo = new Button
            {
                Text = "↶回退",
                Dock = DockStyle.Right,
                Width = 50,
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.White,
                ForeColor = Color.FromArgb(24, 90, 189),
                Font = new Font("Microsoft YaHei UI", 7.8f, FontStyle.Bold)
            };
            btnHdrUndo.FlatAppearance.BorderColor = Color.White;
            btnHdrUndo.Click += delegate { if (_controller != null) _controller.UndoActiveReport(); };

            topHeader.Controls.Add(hdrTitle);
            topHeader.Controls.Add(_btnToggleFieldDescHeader);
            topHeader.Controls.Add(btnHdrUndo);
            topHeader.Controls.Add(btnHdrRedo);

            _tabs = new TabControl
            {
                Dock = DockStyle.Fill
            };

            TabPage tabAnalysis = new TabPage("分析布局");
            TabPage tabComponents = new TabPage("显示与计划");
            TabPage tabInfo = new TabPage("数据源信息");
            TabPage tabAi = new TabPage("大岩AI助手");
            tabAnalysis.BackColor = Color.FromArgb(248, 250, 252);
            tabComponents.BackColor = Color.White;
            tabInfo.BackColor = Color.White;
            tabAi.BackColor = Color.FromArgb(248, 250, 252);

            BuildAnalysisTab(tabAnalysis);
            BuildComponentsTab(tabComponents);
            BuildInfoTab(tabInfo);
            BuildAiCopilotTab(tabAi);

            _tabs.TabPages.Add(tabAnalysis);
            _tabs.TabPages.Add(tabComponents);
            _tabs.TabPages.Add(tabInfo);
            _tabs.TabPages.Add(tabAi);

            this.Controls.Add(_tabs);
            this.Controls.Add(topHeader);
        }

        private void BuildAnalysisTab(TabPage page)
        {
            Panel scroll = new Panel { Dock = DockStyle.Fill, AutoScroll = true, Padding = new Padding(8) };

            _lblSourceTitle = new Label
            {
                Text = "尚未插入数据源（点击上方按钮快速开始）",
                AutoSize = false,
                Height = 24,
                Dock = DockStyle.Top,
                ForeColor = Color.FromArgb(15, 59, 102),
                Font = new Font("Microsoft YaHei UI", 8.5f, FontStyle.Bold)
            };

            Button btnBuiltin = MakeSmallBtn("内置预算模型", Color.FromArgb(24, 90, 189), Color.White);
            btnBuiltin.Click += delegate { if (_controller != null) _controller.ActionInsertBuiltinModel(); };

            Button btnCleanSheet = MakeSmallBtn("治理当前表", Color.FromArgb(16, 124, 65), Color.White);
            btnCleanSheet.Click += delegate { if (_controller != null) _controller.ActionOpenLocalGovernanceWizard(); };

            Button btnMysql = MakeSmallBtn("连接MySQL", Color.FromArgb(71, 85, 105), Color.White);
            btnMysql.Click += delegate { if (_controller != null) _controller.ActionOpenMysqlDialog(); };
            TableLayoutPanel quickBar = MakeUniformButtonRow(btnBuiltin, btnCleanSheet, btnMysql);
            quickBar.Dock = DockStyle.Top;
            quickBar.Height = 30;

            FlowLayoutPanel modeBar = new FlowLayoutPanel { Dock = DockStyle.Top, Height = 30, BackColor = Color.FromArgb(239, 246, 255), Padding = new Padding(4, 3, 4, 2) };
            _rbCrosstab = new RadioButton { Text = "交叉分析 (可拖入字段)", Checked = true, AutoSize = true, Font = new Font("Microsoft YaHei UI", 8.3f, FontStyle.Bold), ForeColor = Color.FromArgb(24, 90, 189) };
            _rbDetail = new RadioButton { Text = "明细列表", AutoSize = true, Font = new Font("Microsoft YaHei UI", 8.3f) };
            _rbCrosstab.CheckedChanged += delegate
            {
                if (_suppressEvents || !_rbCrosstab.Checked || _controller == null) return;
                _controller.ActionSetDetailMode(false);
            };
            _rbDetail.CheckedChanged += delegate
            {
                if (_suppressEvents || !_rbDetail.Checked || _controller == null) return;
                _controller.ActionSetDetailMode(true);
            };
            modeBar.Controls.Add(_rbCrosstab);
            modeBar.Controls.Add(_rbDetail);
            WireCrosstabDropZone(modeBar);
            WireCrosstabDropZone(_rbCrosstab);

            // 1. Free Fields
            GroupBox grpFree = new GroupBox { Text = "1. 自由列 (按住可拖入 行 / 列 / 交叉分析 / 指标)", Dock = DockStyle.Top, Height = 148 };
            _lstFree = new ListBox { Dock = DockStyle.Fill, IntegralHeight = false };
            Button btnToRow = MakeSmallBtn("+移入行", Color.FromArgb(239, 246, 255), Color.FromArgb(24, 90, 189));
            btnToRow.Click += delegate { MoveSelectedField(_lstFree, "ROW"); };
            Button btnToCol = MakeSmallBtn("+移入列", Color.FromArgb(239, 246, 255), Color.FromArgb(24, 90, 189));
            btnToCol.Click += delegate { MoveSelectedField(_lstFree, "COL"); };
            Button btnToMea = MakeSmallBtn("+移入指标", Color.FromArgb(236, 253, 245), Color.FromArgb(16, 124, 65));
            btnToMea.Click += delegate { MoveSelectedField(_lstFree, "MEASURE"); };
            Button btnFlt = MakeSmallBtn("过滤...", Color.White, Color.Black);
            btnFlt.Click += delegate
            {
                FieldItemTag tag = _lstFree.SelectedItem as FieldItemTag;
                if (tag != null && _controller != null) _controller.ActionOpenMemberFilterForDimension(tag.Key);
            };
            TableLayoutPanel freeBtns = MakeUniformButtonRow(btnToRow, btnToCol, btnToMea, btnFlt);
            grpFree.Controls.Add(_lstFree);
            grpFree.Controls.Add(freeBtns);

            // 2. Row Dimensions (Guaranteed visible Delete + Reorder + Move to Col + Full Drag & Drop!)
            GroupBox grpRows = new GroupBox { Text = "2. 行维度 (Rows · 可拖拽到列/交叉分析 或点 ×删除)", Dock = DockStyle.Top, Height = 126 };
            _lstRows = new ListBox { Dock = DockStyle.Fill, IntegralHeight = false };
            Button btnRowUp = MakeSmallBtn("↑上移", Color.White, Color.Black);
            btnRowUp.Click += delegate { ReorderSelected(_lstRows, true, -1); };
            Button btnRowDn = MakeSmallBtn("↓下移", Color.White, Color.Black);
            btnRowDn.Click += delegate { ReorderSelected(_lstRows, true, 1); };
            Button btnRowToCol = MakeSmallBtn("→移列", Color.FromArgb(239, 246, 255), Color.FromArgb(24, 90, 189));
            btnRowToCol.Click += delegate { MoveSelectedField(_lstRows, "COL"); };
            Button btnRowRem = MakeSmallBtn("×删除", Color.FromArgb(254, 242, 242), Color.FromArgb(185, 28, 28));
            btnRowRem.Font = new Font("Microsoft YaHei UI", 8f, FontStyle.Bold);
            btnRowRem.Click += delegate { MoveSelectedField(_lstRows, "FREE"); };
            TableLayoutPanel rowBtns = MakeUniformButtonRow(btnRowUp, btnRowDn, btnRowToCol, btnRowRem);
            grpRows.Controls.Add(_lstRows);
            grpRows.Controls.Add(rowBtns);

            // 3. Column Dimensions (Dropping here automatically switches to Crosstab!)
            GroupBox grpCols = new GroupBox { Text = "3. 列维度 (Columns · 拖入自动切换交叉分析)", Dock = DockStyle.Top, Height = 114 };
            _lstCols = new ListBox { Dock = DockStyle.Fill, IntegralHeight = false };
            Button btnColUp = MakeSmallBtn("↑上移", Color.White, Color.Black);
            btnColUp.Click += delegate { ReorderSelected(_lstCols, false, -1); };
            Button btnColDn = MakeSmallBtn("↓下移", Color.White, Color.Black);
            btnColDn.Click += delegate { ReorderSelected(_lstCols, false, 1); };
            Button btnColToRow = MakeSmallBtn("→移行", Color.FromArgb(239, 246, 255), Color.FromArgb(24, 90, 189));
            btnColToRow.Click += delegate { MoveSelectedField(_lstCols, "ROW"); };
            Button btnColRem = MakeSmallBtn("×删除", Color.FromArgb(254, 242, 242), Color.FromArgb(185, 28, 28));
            btnColRem.Font = new Font("Microsoft YaHei UI", 8f, FontStyle.Bold);
            btnColRem.Click += delegate { MoveSelectedField(_lstCols, "FREE"); };
            TableLayoutPanel colBtns = MakeUniformButtonRow(btnColUp, btnColDn, btnColToRow, btnColRem);
            grpCols.Controls.Add(_lstCols);
            grpCols.Controls.Add(colBtns);

            // 4. Measures
            GroupBox grpMeasures = new GroupBox { Text = "4. 度量指标与计算列 (Measures · 可拖入或 ×删除)", Dock = DockStyle.Top, Height = 135 };
            _lstMeasures = new ListBox { Dock = DockStyle.Fill, IntegralHeight = false };
            _cboAgg = new ComboBox { Dock = DockStyle.Fill, DropDownStyle = ComboBoxStyle.DropDownList, Margin = new Padding(2, 3, 2, 2) };
            _cboAgg.Items.AddRange(new object[] { "SUM", "AVG", "COUNT", "COUNT_DISTINCT", "MAX", "MIN" });
            _cboAgg.SelectedIndex = 0;
            _cboAgg.SelectedIndexChanged += delegate
            {
                if (_suppressEvents || _controller == null) return;
                FieldItemTag tag = _lstMeasures.SelectedItem as FieldItemTag;
                if (tag != null && _cboAgg.SelectedItem != null)
                {
                    AggKind ak = (AggKind)Enum.Parse(typeof(AggKind), Convert.ToString(_cboAgg.SelectedItem));
                    _controller.ActionChangeMeasureAggregation(tag.Key, ak);
                }
            };
            Button btnAddCalc = MakeSmallBtn("+计算列", Color.FromArgb(255, 237, 213), Color.FromArgb(194, 65, 12));
            btnAddCalc.Click += delegate { if (_controller != null) _controller.ActionOpenCustomCalcDialog(); };
            Button btnMRem = MakeSmallBtn("×删除", Color.FromArgb(254, 242, 242), Color.FromArgb(185, 28, 28));
            btnMRem.Font = new Font("Microsoft YaHei UI", 8f, FontStyle.Bold);
            btnMRem.Click += delegate { MoveSelectedField(_lstMeasures, "FREE"); };
            TableLayoutPanel mBtns = MakeUniformControlRow(_cboAgg, btnAddCalc, btnMRem);
            grpMeasures.Controls.Add(_lstMeasures);
            grpMeasures.Controls.Add(mBtns);

            WireFieldListDragAndDrop(_lstFree, grpFree, "FREE");
            WireFieldListDragAndDrop(_lstRows, grpRows, "ROW");
            WireFieldListDragAndDrop(_lstCols, grpCols, "COL");
            WireFieldListDragAndDrop(_lstMeasures, grpMeasures, "MEASURE");

            // 5. Active Filters & Conditions/Alerts/Sort Status (Click any chip × to cancel immediately!)
            GroupBox grpFilters = new GroupBox { Text = "5. 当前生效过滤/条件/排序 (点击 × 立即取消)", Dock = DockStyle.Top, Height = 92 };
            _pnlFilters = new FlowLayoutPanel { Dock = DockStyle.Fill, AutoScroll = true };
            grpFilters.Controls.Add(_pnlFilters);

            // Master Field Description On/Off Switch Bar (Always accessible at bottom of Analysis tab!)
            _btnToggleFieldDescBottom = new Button
            {
                Text = "👁 字段描述开关：已开启（点击关闭全部悬停弹窗与说明）",
                Dock = DockStyle.Bottom,
                Height = 28,
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.FromArgb(220, 252, 231),
                ForeColor = Color.FromArgb(21, 128, 61),
                Font = new Font("Microsoft YaHei UI", 8f, FontStyle.Bold),
                TextAlign = ContentAlignment.MiddleCenter
            };
            _btnToggleFieldDescBottom.FlatAppearance.BorderColor = Color.FromArgb(134, 239, 172);
            _btnToggleFieldDescBottom.Click += delegate
            {
                if (_controller != null)
                {
                    _controller.SetFieldDescriptionsEnabled(!_controller.GetFieldDescriptionsEnabled());
                }
            };

            // 6. Live Field Logic / Formula / SQL Hover Inspector (completely hidden when master switch is OFF!)
            _grpHoverLogic = new GroupBox
            {
                Text = "6. 字段取值逻辑预览 (悬停上方任意字段查看 公式 / SQL)",
                Dock = DockStyle.Bottom,
                Height = 122,
                Padding = new Padding(4)
            };
            _txtHoverLogic = new TextBox
            {
                Dock = DockStyle.Fill,
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Vertical,
                BackColor = Color.FromArgb(15, 23, 42),
                ForeColor = Color.FromArgb(226, 232, 240),
                Font = new Font("Consolas", 8.2f),
                Text = "将鼠标悬停在上方【自由列 / 行维度 / 列维度 / 度量指标】或 Excel 表头字段上，即可即时查看该字段的来源、计算公式与等价 SQL 写法。"
            };
            _grpHoverLogic.Controls.Add(_txtHoverLogic);

            _fieldToolTip = new ToolTip
            {
                AutoPopDelay = 30000,
                InitialDelay = 160,
                ReshowDelay = 80,
                ShowAlways = true,
                ToolTipIcon = ToolTipIcon.Info,
                ToolTipTitle = "数棱智析 · 字段取值逻辑 (公式 / SQL)"
            };
            AttachListHover(_lstFree, false);
            AttachListHover(_lstRows, false);
            AttachListHover(_lstCols, false);
            AttachListHover(_lstMeasures, true);

            // Dock.Top stacks in reverse Z-order in WinForms!
            scroll.Controls.Add(grpFilters);
            scroll.Controls.Add(grpMeasures);
            scroll.Controls.Add(grpCols);
            scroll.Controls.Add(grpRows);
            scroll.Controls.Add(grpFree);
            scroll.Controls.Add(modeBar);
            scroll.Controls.Add(quickBar);
            scroll.Controls.Add(_lblSourceTitle);
            page.Controls.Add(scroll);
            page.Controls.Add(_grpHoverLogic);
            page.Controls.Add(_btnToggleFieldDescBottom);
        }

        private TableLayoutPanel MakeUniformButtonRow(params Button[] buttons)
        {
            Control[] ctrls = new Control[buttons.Length];
            for (int i = 0; i < buttons.Length; i++) ctrls[i] = buttons[i];
            return MakeUniformControlRow(ctrls);
        }

        private TableLayoutPanel MakeUniformControlRow(params Control[] ctrls)
        {
            TableLayoutPanel tbl = new TableLayoutPanel
            {
                Dock = DockStyle.Bottom,
                Height = 28,
                RowCount = 1,
                ColumnCount = ctrls.Length,
                Margin = new Padding(0),
                Padding = new Padding(1, 1, 1, 1)
            };
            tbl.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
            float pct = 100f / Math.Max(1, ctrls.Length);
            for (int i = 0; i < ctrls.Length; i++)
            {
                tbl.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, pct));
                Control c = ctrls[i];
                if (c is Button)
                {
                    c.Dock = DockStyle.Fill;
                    c.Margin = new Padding(1, 1, 1, 1);
                }
                tbl.Controls.Add(c, i, 0);
            }
            return tbl;
        }

        private void WireCrosstabDropZone(Control targetCtrl)
        {
            if (targetCtrl == null) return;
            targetCtrl.AllowDrop = true;
            Color origBg = targetCtrl.BackColor;
            targetCtrl.DragEnter += delegate(object sender, DragEventArgs e)
            {
                if (e.Data != null && e.Data.GetDataPresent(typeof(DragFieldPayload)))
                {
                    e.Effect = DragDropEffects.Move;
                    targetCtrl.BackColor = Color.FromArgb(191, 219, 254);
                }
                else e.Effect = DragDropEffects.None;
            };
            targetCtrl.DragLeave += delegate { targetCtrl.BackColor = origBg; };
            targetCtrl.DragDrop += delegate(object sender, DragEventArgs e)
            {
                targetCtrl.BackColor = origBg;
                if (_controller == null || e.Data == null) return;
                DragFieldPayload payload = e.Data.GetData(typeof(DragFieldPayload)) as DragFieldPayload;
                if (payload != null && !string.IsNullOrEmpty(payload.FieldKey))
                {
                    _controller.MoveOrDropField(payload.FieldKey, "CROSSTAB", -1);
                }
            };
        }

        private void WireFieldListDragAndDrop(ListBox lb, GroupBox parentGroup, string axisName)
        {
            if (lb == null) return;
            lb.AllowDrop = true;
            if (parentGroup != null) parentGroup.AllowDrop = true;

            lb.MouseDown += delegate(object sender, MouseEventArgs e)
            {
                if (e.Button == MouseButtons.Left)
                {
                    int idx = lb.IndexFromPoint(e.Location);
                    if (idx >= 0 && idx < lb.Items.Count)
                    {
                        lb.SelectedIndex = idx;
                        _dragOriginBox = lb;
                        _dragOriginIdx = idx;
                        _dragOriginPoint = e.Location;
                    }
                    else
                    {
                        _dragOriginBox = null;
                        _dragOriginIdx = -1;
                    }
                }
                else if (e.Button == MouseButtons.Right)
                {
                    int rIdx = lb.IndexFromPoint(e.Location);
                    if (rIdx >= 0 && rIdx < lb.Items.Count) lb.SelectedIndex = rIdx;
                }
            };

            lb.MouseUp += delegate
            {
                _dragOriginBox = null;
                _dragOriginIdx = -1;
            };

            lb.MouseMove += delegate(object sender, MouseEventArgs e)
            {
                if (e.Button == MouseButtons.Left && _dragOriginBox == lb && _dragOriginIdx >= 0 && _dragOriginIdx < lb.Items.Count)
                {
                    if (Math.Abs(e.X - _dragOriginPoint.X) >= 4 || Math.Abs(e.Y - _dragOriginPoint.Y) >= 4)
                    {
                        FieldItemTag tag = lb.Items[_dragOriginIdx] as FieldItemTag;
                        int srcIdx = _dragOriginIdx;
                        _dragOriginBox = null;
                        _dragOriginIdx = -1;
                        if (tag != null)
                        {
                            if (_fieldToolTip != null) _fieldToolTip.Hide(lb);
                            DragFieldPayload payload = new DragFieldPayload
                            {
                                SourceAxis = axisName,
                                FieldKey = tag.Key,
                                SourceIndex = srcIdx
                            };
                            lb.DoDragDrop(payload, DragDropEffects.Move);
                        }
                    }
                }
            };

            lb.KeyDown += delegate(object sender, KeyEventArgs e)
            {
                if ((e.KeyCode == Keys.Delete || e.KeyCode == Keys.Back) && axisName != "FREE")
                {
                    FieldItemTag tag = lb.SelectedItem as FieldItemTag;
                    if (tag != null && _controller != null)
                    {
                        _controller.MoveOrDropField(tag.Key, "FREE", -1);
                        e.Handled = true;
                    }
                }
            };

            lb.DoubleClick += delegate
            {
                FieldItemTag tag = lb.SelectedItem as FieldItemTag;
                if (tag == null || _controller == null) return;
                if (axisName == "FREE")
                {
                    string nextAxis = tag.Text != null && tag.Text.StartsWith("[#]") ? "MEASURE" : "ROW";
                    _controller.MoveOrDropField(tag.Key, nextAxis, -1);
                }
                else if (axisName == "ROW")
                {
                    _controller.MoveOrDropField(tag.Key, "COL", -1);
                }
                else if (axisName == "COL")
                {
                    _controller.MoveOrDropField(tag.Key, "ROW", -1);
                }
            };

            // Context menu on right-click for quick move/delete
            ContextMenuStrip cms = new ContextMenuStrip();
            if (axisName != "ROW")
            {
                cms.Items.Add("→ 移入【行维度 (Rows)】", null, delegate
                {
                    FieldItemTag t = lb.SelectedItem as FieldItemTag;
                    if (t != null && _controller != null) _controller.MoveOrDropField(t.Key, "ROW", -1);
                });
            }
            if (axisName != "COL")
            {
                cms.Items.Add("→ 移入【列维度 (Columns · 交叉分析)】", null, delegate
                {
                    FieldItemTag t = lb.SelectedItem as FieldItemTag;
                    if (t != null && _controller != null) _controller.MoveOrDropField(t.Key, "COL", -1);
                });
            }
            if (axisName != "MEASURE")
            {
                cms.Items.Add("→ 移入【度量指标 (Measures)】", null, delegate
                {
                    FieldItemTag t = lb.SelectedItem as FieldItemTag;
                    if (t != null && _controller != null) _controller.MoveOrDropField(t.Key, "MEASURE", -1);
                });
            }
            if (axisName != "FREE")
            {
                if (cms.Items.Count > 0) cms.Items.Add(new ToolStripSeparator());
                ToolStripItem delItem = cms.Items.Add("× 从当前区域删除 (移回自由列)", null, delegate
                {
                    FieldItemTag t = lb.SelectedItem as FieldItemTag;
                    if (t != null && _controller != null) _controller.MoveOrDropField(t.Key, "FREE", -1);
                });
                delItem.ForeColor = Color.FromArgb(185, 28, 28);
            }
            lb.ContextMenuStrip = cms;

            Color origListBg = lb.BackColor;
            DragEventHandler onDragOver = delegate(object sender, DragEventArgs e)
            {
                if (e.Data != null && e.Data.GetDataPresent(typeof(DragFieldPayload)))
                {
                    e.Effect = DragDropEffects.Move;
                    lb.BackColor = Color.FromArgb(239, 246, 255);
                }
                else e.Effect = DragDropEffects.None;
            };
            EventHandler onDragLeave = delegate { lb.BackColor = origListBg; };
            DragEventHandler onDragDrop = delegate(object sender, DragEventArgs e)
            {
                lb.BackColor = origListBg;
                if (_controller == null || e.Data == null) return;
                DragFieldPayload payload = e.Data.GetData(typeof(DragFieldPayload)) as DragFieldPayload;
                if (payload == null || string.IsNullOrEmpty(payload.FieldKey)) return;

                int insertIdx = -1;
                if (sender == lb)
                {
                    Point clientPt = lb.PointToClient(new Point(e.X, e.Y));
                    int hitIdx = lb.IndexFromPoint(clientPt);
                    if (hitIdx >= 0 && hitIdx < lb.Items.Count)
                    {
                        Rectangle itemRect = lb.GetItemRectangle(hitIdx);
                        insertIdx = clientPt.Y >= itemRect.Top + (itemRect.Height / 2) ? hitIdx + 1 : hitIdx;
                    }
                    else
                    {
                        insertIdx = lb.Items.Count;
                    }
                }
                _controller.MoveOrDropField(payload.FieldKey, axisName, insertIdx);
            };

            lb.DragEnter += onDragOver;
            lb.DragOver += onDragOver;
            lb.DragLeave += onDragLeave;
            lb.DragDrop += onDragDrop;

            if (parentGroup != null)
            {
                parentGroup.DragEnter += onDragOver;
                parentGroup.DragOver += onDragOver;
                parentGroup.DragLeave += onDragLeave;
                parentGroup.DragDrop += onDragDrop;
            }
        }

        private void AttachListHover(ListBox lb, bool isMeasureBox)
        {
            if (lb == null) return;
            lb.MouseMove += delegate(object sender, MouseEventArgs e)
            {
                if (_controller == null || !_controller.GetFieldDescriptionsEnabled())
                {
                    if (_fieldToolTip != null) _fieldToolTip.SetToolTip(lb, "");
                    return;
                }
                if (e.Button == MouseButtons.Left) return; // Never pop up tooltip while dragging!
                int idx = lb.IndexFromPoint(e.Location);
                if (idx < 0 || idx >= lb.Items.Count)
                {
                    if (_lastHoverKey != null && _lastHoverKey.StartsWith(lb.GetHashCode() + ":"))
                    {
                        _lastHoverKey = null;
                        _fieldToolTip.SetToolTip(lb, "");
                    }
                    return;
                }
                FieldItemTag tag = lb.Items[idx] as FieldItemTag;
                if (tag == null) return;
                string hoverId = lb.GetHashCode() + ":" + tag.Key + ":" + idx;
                if (hoverId == _lastHoverKey) return;
                _lastHoverKey = hoverId;

                string tipText = _controller.GetFieldHoverExplanation(tag.Key, isMeasureBox);
                if (!string.IsNullOrEmpty(tipText))
                {
                    _fieldToolTip.SetToolTip(lb, tipText);
                    if (_txtHoverLogic != null) _txtHoverLogic.Text = tipText;
                }
            };
            lb.MouseLeave += delegate
            {
                _lastHoverKey = null;
                if (_fieldToolTip != null) _fieldToolTip.SetToolTip(lb, "");
            };
        }

        private void BuildComponentsTab(TabPage page)
        {
            FlowLayoutPanel flow = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                FlowDirection = FlowDirection.TopDown,
                WrapContents = false,
                AutoScroll = true,
                Padding = new Padding(12)
            };

            _chkGrandTotal = new CheckBox { Text = "显示底部/顶部列总计行 (Grand Total)", AutoSize = true, Checked = true };
            _chkRowTotal = new CheckBox { Text = "显示右侧行汇总列 (Row Totals)", AutoSize = true, Checked = true };
            _chkTotalsTop = new CheckBox { Text = "将总计行置顶显示 (Totals at Top)", AutoSize = true };
            _chkCompactRows = new CheckBox { Text = "行维度紧凑树形层级合并显示", AutoSize = true };

            EventHandler chkHandler = delegate
            {
                if (_suppressEvents || _controller == null) return;
                _controller.ActionUpdateDisplayFlags(
                    _chkGrandTotal.Checked,
                    _chkRowTotal.Checked,
                    _chkTotalsTop.Checked,
                    _chkCompactRows.Checked
                );
            };
            _chkGrandTotal.CheckedChanged += chkHandler;
            _chkRowTotal.CheckedChanged += chkHandler;
            _chkTotalsTop.CheckedChanged += chkHandler;
            _chkCompactRows.CheckedChanged += chkHandler;

            Label lblScale = new Label { Text = "度量数量级缩放因子 (Scaling Factor)：", AutoSize = true, Margin = new Padding(0, 10, 0, 3) };
            _cboScale = new ComboBox { Width = 240, DropDownStyle = ComboBoxStyle.DropDownList };
            _cboScale.Items.AddRange(new object[] { "原始单位 (×1)", "千元单位 (÷1,000)", "万元单位 (÷10,000)" });
            _cboScale.SelectedIndex = 0;
            _cboScale.SelectedIndexChanged += delegate
            {
                if (_suppressEvents || _controller == null) return;
                double div = _cboScale.SelectedIndex == 2 ? 10000.0 : (_cboScale.SelectedIndex == 1 ? 1000.0 : 1.0);
                _controller.ActionSetScalingDivisor(div);
            };

            Label lblTheme = new Label { Text = "交叉表视觉主题样式：", AutoSize = true, Margin = new Padding(0, 10, 0, 3) };
            _cboTheme = new ComboBox { Width = 240, DropDownStyle = ComboBoxStyle.DropDownList };
            _cboTheme.Items.AddRange(new object[] { "经典商务蓝 (Classic Blue)", "翡翠绿财务 (Emerald Finance)", "极简审计灰 (Minimal Audit)" });
            _cboTheme.SelectedIndex = 0;
            _cboTheme.SelectedIndexChanged += delegate
            {
                if (_suppressEvents || _controller == null) return;
                ReportThemeStyle th = _cboTheme.SelectedIndex == 1
                    ? ReportThemeStyle.EmeraldFinance
                    : (_cboTheme.SelectedIndex == 2 ? ReportThemeStyle.MinimalAudit : ReportThemeStyle.ClassicBlue);
                _controller.ActionSetTheme(th);
            };

            _chkPlanningMode = new CheckBox
            {
                Text = "启用全面预算【更改/输入就绪】模式",
                AutoSize = true,
                ForeColor = Color.FromArgb(16, 124, 65),
                Font = new Font("Microsoft YaHei UI", 9f, FontStyle.Bold),
                Margin = new Padding(0, 14, 0, 6)
            };
            _chkPlanningMode.CheckedChanged += delegate
            {
                if (_suppressEvents || _controller == null) return;
                _controller.ActionSetPlanningMode(_chkPlanningMode.Checked);
            };

            Button btnRecalc = MakeSmallBtn("执行计划重算 / 顶层分摊", Color.FromArgb(24, 90, 189), Color.White);
            btnRecalc.Width = 220;
            btnRecalc.Height = 28;
            btnRecalc.Click += delegate { if (_controller != null) _controller.ActionRecalculatePlanning(); };

            Button btnSavePlan = MakeSmallBtn("保存计划回写数据", Color.FromArgb(16, 124, 65), Color.White);
            btnSavePlan.Width = 220;
            btnSavePlan.Height = 28;
            btnSavePlan.Click += delegate { if (_controller != null) _controller.ActionSavePlanningData(); };

            flow.Controls.AddRange(new Control[]
            {
                _chkGrandTotal, _chkRowTotal, _chkTotalsTop, _chkCompactRows,
                lblScale, _cboScale, lblTheme, _cboTheme,
                _chkPlanningMode, btnRecalc, btnSavePlan
            });
            page.Controls.Add(flow);
        }

        private void BuildInfoTab(TabPage page)
        {
            _txtInfoSummary = new TextBox
            {
                Dock = DockStyle.Fill,
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Vertical,
                BackColor = Color.FromArgb(248, 250, 252),
                Font = new Font("Consolas", 9f)
            };
            page.Controls.Add(_txtInfoSummary);
        }

        private void BuildAiCopilotTab(TabPage page)
        {
            Panel scroll = new Panel { Dock = DockStyle.Fill, AutoScroll = true, Padding = new Padding(8) };

            Label lblBanner = new Label
            {
                Text = "✦ 大岩AI · Gemini Agent (操控 Excel + MySQL)",
                Dock = DockStyle.Top,
                Height = 24,
                ForeColor = Color.FromArgb(91, 33, 182),
                Font = new Font("Microsoft YaHei UI", 8.5f, FontStyle.Bold)
            };

            GroupBox grpQuick = new GroupBox
            {
                Text = "1. API 连接、Agent 独立窗与跨表工具",
                Dock = DockStyle.Top,
                Height = 148,
                Padding = new Padding(6)
            };
            FlowLayoutPanel flwQuick = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                WrapContents = true,
                AutoScroll = true
            };

            Button bAgentWin = MakeSmallBtn("🤖 独立Agent窗", Color.FromArgb(109, 40, 217), Color.White);
            bAgentWin.Width = 96;
            bAgentWin.Click += delegate { if (_controller != null) _controller.ActionOpenAiAgentWorkspace(); };

            Button bSqlDebug = MakeSmallBtn("◎ SQL逐位核对", Color.FromArgb(2, 132, 199), Color.White);
            bSqlDebug.Width = 96;
            bSqlDebug.Click += delegate { if (_controller != null) _controller.ActionOpenSqlStepDebugger(""); };

            Button bApiCfg = MakeSmallBtn("⚙ API连接设置", Color.FromArgb(24, 90, 189), Color.White);
            bApiCfg.Width = 96;
            bApiCfg.Click += delegate { AiOfficeAndCrossSheetEngine.ShowLlmConfigDialog(); };

            Button bDemo = MakeSmallBtn("生成多表演练", Color.FromArgb(237, 233, 254), Color.FromArgb(91, 33, 182));
            bDemo.Width = 92;
            bDemo.Click += delegate { RunAiQuickAction(delegate { return _controller.GenerateCrossSheetDemoWorkbook(); }); };

            Button bLookup = MakeSmallBtn("跨表智能匹配", Color.FromArgb(219, 234, 254), Color.FromArgb(24, 90, 189));
            bLookup.Width = 92;
            bLookup.Click += delegate { if (_controller != null) _controller.ActionShowCrossSheetLookup(); };

            Button bMerge = MakeSmallBtn("多Sheet合并", Color.FromArgb(209, 250, 229), Color.FromArgb(6, 78, 59));
            bMerge.Width = 88;
            bMerge.Click += delegate { if (_controller != null) _controller.ActionShowMergeSheetsWizard(); };

            Button bRec = MakeSmallBtn("双表差异对账", Color.FromArgb(254, 243, 199), Color.FromArgb(146, 64, 14));
            bRec.Width = 92;
            bRec.Click += delegate { if (_controller != null) _controller.ActionShowReconcileWizard(); };

            Button bFormula = MakeSmallBtn("自然语言公式", Color.FromArgb(237, 233, 254), Color.FromArgb(91, 33, 182));
            bFormula.Width = 92;
            bFormula.Click += delegate { if (_controller != null) _controller.ActionShowAiFormulaDialog(); };

            Button bFix = MakeSmallBtn("报错一键修复", Color.FromArgb(254, 226, 226), Color.FromArgb(185, 28, 28));
            bFix.Width = 92;
            bFix.Click += delegate { RunAiQuickAction(delegate { return _controller.DiagnoseAndFixSheetFormulaErrors(true); }); };

            Button bToc = MakeSmallBtn("全簿目录页", Color.White, Color.FromArgb(15, 59, 102));
            bToc.Width = 88;
            bToc.Click += delegate { RunAiQuickAction(delegate { return _controller.GenerateWorkbookTocSheet(); }); };

            flwQuick.Controls.AddRange(new Control[] { bAgentWin, bSqlDebug, bApiCfg, bDemo, bLookup, bMerge, bRec, bFormula, bFix, bToc });
            grpQuick.Controls.Add(flwQuick);

            GroupBox grpPrompt = new GroupBox
            {
                Text = "2. Gemini Agent 指令台 (直接操控 Excel 与 MySQL)",
                Dock = DockStyle.Top,
                Height = 165,
                Padding = new Padding(6)
            };
            ComboBox cboTemplates = new ComboBox
            {
                Dock = DockStyle.Top,
                DropDownStyle = ComboBoxStyle.DropDownList
            };
            cboTemplates.Items.AddRange(new object[]
            {
                "查询 MySQL 的 sap_ao_db.test1 表数据导入到 Excel 新工作表并总结",
                "用 SQL 按大区汇总 MySQL 中 sap_ao_db.test1 的金额写入 Excel 并插柱状图",
                "从产品标准价目表按产品编码匹配标准单价",
                "计算签约数量乘以标准单价",
                "把华东分部月报和华南分部月报合并成总表"
            });

            _txtAiPrompt = new TextBox
            {
                Dock = DockStyle.Fill,
                Multiline = true,
                ScrollBars = ScrollBars.Vertical,
                Text = "从产品标准价目表按产品编码匹配标准单价"
            };
            cboTemplates.SelectedIndexChanged += delegate
            {
                if (cboTemplates.SelectedItem != null)
                    _txtAiPrompt.Text = Convert.ToString(cboTemplates.SelectedItem);
            };

            Button btnRunPrompt = new Button
            {
                Text = "✦ 立即执行 大岩AI 指令",
                Dock = DockStyle.Bottom,
                Height = 30,
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.FromArgb(124, 58, 237),
                ForeColor = Color.White,
                Font = new Font("Microsoft YaHei UI", 8.5f, FontStyle.Bold)
            };
            btnRunPrompt.Click += delegate
            {
                RunAiQuickAction(delegate { return _controller.ExecuteAiCopilotPrompt(_txtAiPrompt.Text); });
            };

            grpPrompt.Controls.Add(_txtAiPrompt);
            grpPrompt.Controls.Add(cboTemplates);
            grpPrompt.Controls.Add(btnRunPrompt);

            GroupBox grpConsole = new GroupBox
            {
                Text = "3. AI 执行反馈与生成的公式/SQL日志",
                Dock = DockStyle.Top,
                Height = 195,
                Padding = new Padding(6)
            };
            _txtAiOutput = new TextBox
            {
                Dock = DockStyle.Fill,
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Vertical,
                BackColor = Color.FromArgb(15, 23, 42),
                ForeColor = Color.FromArgb(167, 243, 208),
                Font = new Font("Consolas", 8.3f),
                Text = "就绪：内置确定性跨表匹配、多Sheet合并、对账核对与自然语言公式编译器已激活（无需联网或填Key即可使用；亦可点击顶部【演练与配置】接入 DeepSeek / 通义千问 API）。"
            };
            grpConsole.Controls.Add(_txtAiOutput);

            scroll.Controls.Add(grpConsole);
            scroll.Controls.Add(grpPrompt);
            scroll.Controls.Add(grpQuick);
            scroll.Controls.Add(lblBanner);
            page.Controls.Add(scroll);
        }

        private delegate string AiFuncDelegate();

        private void RunAiQuickAction(AiFuncDelegate fn)
        {
            if (_controller == null || fn == null) return;
            try
            {
                string res = fn();
                if (_txtAiOutput != null)
                {
                    _txtAiOutput.Text = "[" + DateTime.Now.ToString("HH:mm:ss") + "] " + res + "\r\n\r\n" + _txtAiOutput.Text;
                }
            }
            catch (Exception ex)
            {
                if (_txtAiOutput != null)
                {
                    _txtAiOutput.Text = "[ERROR] " + ex.Message + "\r\n" + _txtAiOutput.Text;
                }
            }
        }

        private Button MakeSmallBtn(string text, Color bg, Color fg)
        {
            Button b = new Button
            {
                Text = text,
                Width = 68,
                Height = 24,
                FlatStyle = FlatStyle.Flat,
                BackColor = bg,
                ForeColor = fg,
                Font = new Font("Microsoft YaHei UI", 8f)
            };
            b.FlatAppearance.BorderColor = Color.FromArgb(203, 213, 225);
            return b;
        }

        private void MoveSelectedField(ListBox listBox, string targetAxis)
        {
            if (_controller == null || listBox.SelectedItem == null) return;
            FieldItemTag tag = listBox.SelectedItem as FieldItemTag;
            if (tag != null)
            {
                _controller.ActionMoveField(tag.Key, targetAxis);
            }
        }

        private void ReorderSelected(ListBox listBox, bool isRowAxis, int delta)
        {
            if (_controller == null || listBox.SelectedIndex < 0) return;
            _controller.ActionReorderDimension(isRowAxis, listBox.SelectedIndex, delta);
        }

        public string GetFieldsSummary()
        {
            List<string> r = new List<string>();
            List<string> c = new List<string>();
            List<string> m = new List<string>();
            List<string> f = new List<string>();
            if (_lstRows != null) { foreach (object o in _lstRows.Items) r.Add(Convert.ToString(o)); }
            if (_lstCols != null) { foreach (object o in _lstCols.Items) c.Add(Convert.ToString(o)); }
            if (_lstMeasures != null) { foreach (object o in _lstMeasures.Items) m.Add(Convert.ToString(o)); }
            if (_lstFree != null) { foreach (object o in _lstFree.Items) f.Add(Convert.ToString(o)); }
            string mode = (_rbCrosstab != null && _rbCrosstab.Checked) ? "Crosstab" : "Detail";
            bool descVis = _grpHoverLogic != null && _grpHoverLogic.Visible;
            return string.Format("Title={0}|Mode={1}|FieldDescVisible={2}|Rows={3}|Cols={4}|Measures={5}|Free={6}",
                _lblSourceTitle != null ? _lblSourceTitle.Text : "",
                mode,
                descVis,
                string.Join(",", r.ToArray()),
                string.Join(",", c.ToArray()),
                string.Join(",", m.ToArray()),
                string.Join(",", f.ToArray()));
        }

        public void RefreshFromBinding()
        {
            if (_controller == null) return;
            if (System.Threading.Thread.CurrentThread.ManagedThreadId != _uiThreadId)
            {
                if (this.IsHandleCreated)
                {
                    try { this.BeginInvoke(new MethodInvoker(RefreshFromBinding)); } catch { }
                }
                else if (_uiSyncCtx != null)
                {
                    try { _uiSyncCtx.Post(delegate { RefreshFromBinding(); }, null); } catch { }
                }
                return;
            }
            SheetReportBinding binding = _controller.EnsureActiveSheetSyncedForTaskPane();
            AnalysisDataset ds = binding != null ? _controller.GetDataset(binding.DatasetId) : null;

            _suppressEvents = true;
            try
            {
                _lstFree.Items.Clear();
                _lstRows.Items.Clear();
                _lstCols.Items.Clear();
                _lstMeasures.Items.Clear();
                while (_pnlFilters.Controls.Count > 0)
                {
                    Control chipCtrl = _pnlFilters.Controls[0];
                    _pnlFilters.Controls.RemoveAt(0);
                    try { chipCtrl.Dispose(); } catch { }
                }

                bool descEnabled = _controller.GetFieldDescriptionsEnabled();
                ApplyFieldDescriptionsVisibility(descEnabled);

                if (binding == null || ds == null)
                {
                    _lblSourceTitle.Text = "当前工作表为空（可点击上方按钮或通过 AI 导入数据）";
                    _txtInfoSummary.Text = "提示：当工作表内有表头与数据时，右侧面板会自动同步行、列与指标字段；也可点击上方【内置预算模型】或【连接MySQL】开始。";
                    if (_txtHoverLogic != null && descEnabled)
                    {
                        _txtHoverLogic.Text = "当前工作表暂无数据。一旦数据写入当前 Sheet（包括 AI Agent 查询导入、打开表格或粘贴数据），上方维度与指标列表将自动刷新。";
                    }
                    return;
                }

                LayoutSnapshot lay = binding.CurrentLayout;
                string truncBadge = ds.IsTruncated ? " [⚠ 截断预览]" : "";
                if (binding.IsPassiveDetailBinding)
                {
                    _lblSourceTitle.Text = string.Format("✓ 已同步当前表: {0} ({1}行×{2}列){3}", binding.SheetName, ds.Rows.Count, ds.Columns.Count, truncBadge);
                }
                else
                {
                    _lblSourceTitle.Text = string.Format("{0} ({1}行){2}", ds.Name, ds.Rows.Count, truncBadge);
                }
                _rbDetail.Checked = lay.IsDetailMode;
                _rbCrosstab.Checked = !lay.IsDetailMode;

                HashSet<string> usedKeys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                for (int i = 0; i < lay.RowDimensions.Count; i++)
                {
                    string k = lay.RowDimensions[i];
                    usedKeys.Add(k);
                    DataColumnDef cd = ds.FindColumn(k);
                    _lstRows.Items.Add(new FieldItemTag { Key = k, Text = cd != null ? cd.DisplayName : k });
                }
                for (int i = 0; i < lay.ColDimensions.Count; i++)
                {
                    string k = lay.ColDimensions[i];
                    usedKeys.Add(k);
                    DataColumnDef cd = ds.FindColumn(k);
                    _lstCols.Items.Add(new FieldItemTag { Key = k, Text = cd != null ? cd.DisplayName : k });
                }
                for (int i = 0; i < lay.Measures.Count; i++)
                {
                    SelectedMeasureItem m = lay.Measures[i];
                    usedKeys.Add(m.FieldKey);
                    _lstMeasures.Items.Add(new FieldItemTag
                    {
                        Key = m.FieldKey,
                        Text = string.Format("#{0} [{1}]", m.Label, m.IsCustomCalc ? "公式" : m.Aggregation.ToString())
                    });
                }

                for (int i = 0; i < ds.Columns.Count; i++)
                {
                    DataColumnDef cd = ds.Columns[i];
                    if (usedKeys.Contains(cd.Key)) continue;
                    string prefix = cd.Role == FieldSemanticRole.Measure ? "[#] " : (cd.Role == FieldSemanticRole.Identifier ? "[@] " : "[维] ");
                    _lstFree.Items.Add(new FieldItemTag { Key = cd.Key, Text = prefix + cd.DisplayName });
                }

                // Refresh bottom logic preview ONLY when FieldDescriptionsEnabled is ON!
                if (_txtHoverLogic != null && descEnabled && ds.Columns.Count > 0)
                {
                    string previewKey = lay.Measures.Count > 0
                        ? lay.Measures[0].FieldKey
                        : (lay.RowDimensions.Count > 0 ? lay.RowDimensions[0] : ds.Columns[0].Key);
                    bool previewIsMeasure = lay.Measures.Count > 0;
                    string freshTip = _controller.GetFieldHoverExplanation(previewKey, previewIsMeasure);
                    if (!string.IsNullOrEmpty(freshTip)) _txtHoverLogic.Text = freshTip;
                }

                foreach (KeyValuePair<string, HashSet<string>> kv in lay.AllowedMembersByField)
                {
                    if (kv.Value.Count == 0) continue;
                    DataColumnDef cd = ds.FindColumn(kv.Key);
                    string fKey = kv.Key;
                    Button chip = MakeSmallBtn(
                        (cd != null ? cd.DisplayName : fKey) + "=" + string.Join(",", new List<string>(kv.Value).ToArray()) + " ×",
                        Color.FromArgb(219, 234, 254),
                        Color.FromArgb(24, 90, 189)
                    );
                    chip.AutoSize = true;
                    string allowedValsCsv = string.Join("','", new List<string>(kv.Value).ToArray());
                    string chipTip = string.Format(
                        "【过滤条件】{0} IN ('{1}')\r\n【等价 SQL】WHERE `{2}` IN ('{1}')\r\n点击芯片可移除此筛选。",
                        cd != null ? cd.DisplayName : fKey,
                        allowedValsCsv,
                        cd != null && !string.IsNullOrEmpty(cd.SourceColumnName) ? cd.SourceColumnName : fKey
                    );
                    if (descEnabled && _fieldToolTip != null) _fieldToolTip.SetToolTip(chip, chipTip);
                    chip.MouseEnter += delegate { if (_controller != null && _controller.GetFieldDescriptionsEnabled() && _txtHoverLogic != null) _txtHoverLogic.Text = chipTip; };
                    chip.Click += delegate { _controller.ActionClearFieldFilter(fKey); };
                    _pnlFilters.Controls.Add(chip);
                }

                foreach (KeyValuePair<string, HashSet<string>> kv in lay.ExcludedMembersByField)
                {
                    if (kv.Value.Count == 0) continue;
                    DataColumnDef cd = ds.FindColumn(kv.Key);
                    string fKey = kv.Key;
                    Button chip = MakeSmallBtn(
                        (cd != null ? cd.DisplayName : fKey) + "≠" + string.Join(",", new List<string>(kv.Value).ToArray()) + " ×",
                        Color.FromArgb(254, 226, 226),
                        Color.FromArgb(185, 28, 28)
                    );
                    chip.AutoSize = true;
                    string excludedValsCsv = string.Join("','", new List<string>(kv.Value).ToArray());
                    string chipTip = string.Format(
                        "【排除条件】{0} NOT IN ('{1}')\r\n【等价 SQL】WHERE `{2}` NOT IN ('{1}')\r\n点击芯片可移除此筛选。",
                        cd != null ? cd.DisplayName : fKey,
                        excludedValsCsv,
                        cd != null && !string.IsNullOrEmpty(cd.SourceColumnName) ? cd.SourceColumnName : fKey
                    );
                    if (descEnabled && _fieldToolTip != null) _fieldToolTip.SetToolTip(chip, chipTip);
                    chip.MouseEnter += delegate { if (_controller != null && _controller.GetFieldDescriptionsEnabled() && _txtHoverLogic != null) _txtHoverLogic.Text = chipTip; };
                    chip.Click += delegate { _controller.ActionClearFieldFilter(fKey); };
                    _pnlFilters.Controls.Add(chip);
                }

                if (lay.MeasureFilter != null)
                {
                    Button condChip = MakeSmallBtn(
                        string.Format("条件:{0} {1} ×", lay.MeasureFilter.Operator, lay.MeasureFilter.Value),
                        Color.FromArgb(254, 243, 199),
                        Color.FromArgb(146, 64, 14)
                    );
                    condChip.AutoSize = true;
                    condChip.Click += delegate { _controller.ActionClearMeasureCondition(); };
                    _pnlFilters.Controls.Add(condChip);
                }

                if (!string.IsNullOrEmpty(lay.SortTargetKey))
                {
                    Button sortChip = MakeSmallBtn(
                        "排序:" + (lay.SortAscending ? "升序↑" : "降序↓") + " ×",
                        Color.FromArgb(241, 245, 249),
                        Color.FromArgb(30, 41, 59)
                    );
                    sortChip.AutoSize = true;
                    sortChip.Click += delegate { _controller.ActionClearSort(); };
                    _pnlFilters.Controls.Add(sortChip);
                }

                if (lay.DynamicCalc != DynamicCalcKind.None)
                {
                    Button dynChip = MakeSmallBtn(
                        "计算:" + lay.DynamicCalc + " ×",
                        Color.FromArgb(237, 233, 254),
                        Color.FromArgb(91, 33, 182)
                    );
                    dynChip.AutoSize = true;
                    dynChip.Click += delegate { _controller.ActionClearDynamicCalc(); };
                    _pnlFilters.Controls.Add(dynChip);
                }

                if (lay.SuppressZeros != ZeroSuppressionMode.None)
                {
                    Button zeroChip = MakeSmallBtn(
                        "零值抑制 ×",
                        Color.FromArgb(226, 232, 240),
                        Color.FromArgb(15, 23, 42)
                    );
                    zeroChip.AutoSize = true;
                    zeroChip.Click += delegate { _controller.SetZeroSuppression("NONE"); };
                    _pnlFilters.Controls.Add(zeroChip);
                }

                if (lay.ExceptionRule != null && lay.ExceptionRule.Enabled)
                {
                    Button excChip = MakeSmallBtn(
                        "红绿灯预警 ×",
                        Color.FromArgb(220, 252, 231),
                        Color.FromArgb(21, 128, 61)
                    );
                    excChip.AutoSize = true;
                    excChip.Click += delegate { _controller.ApplyAlertRule(0, 0, false); };
                    _pnlFilters.Controls.Add(excChip);
                }

                if (binding.LockedSemanticKeys.Count > 0)
                {
                    Button lockChip = MakeSmallBtn(
                        "已锁" + binding.LockedSemanticKeys.Count + "格·全解锁 ×",
                        Color.FromArgb(254, 226, 226),
                        Color.FromArgb(185, 28, 28)
                    );
                    lockChip.AutoSize = true;
                    lockChip.Click += delegate { _controller.ActionUnlockAllCells(); };
                    _pnlFilters.Controls.Add(lockChip);
                }

                if (_pnlFilters.Controls.Count > 0)
                {
                    Button resetBtn = MakeSmallBtn(
                        "↺ 回到初始状态",
                        Color.FromArgb(24, 90, 189),
                        Color.White
                    );
                    resetBtn.AutoSize = true;
                    resetBtn.Click += delegate { _controller.BackToInitialState(); };
                    _pnlFilters.Controls.Add(resetBtn);
                }
                else
                {
                    Label emptyHint = new Label
                    {
                        Text = "当前无筛选/条件限制（右键单元格可切片或下钻，操作后此处可一键 × 取消）",
                        AutoSize = true,
                        ForeColor = Color.FromArgb(100, 116, 139),
                        Margin = new Padding(2, 6, 2, 2)
                    };
                    _pnlFilters.Controls.Add(emptyHint);
                }

                _chkGrandTotal.Checked = lay.ShowGrandTotalRow;
                _chkRowTotal.Checked = lay.ShowRowTotalCol;
                _chkTotalsTop.Checked = lay.TotalsAtTop;
                _chkCompactRows.Checked = lay.CompactHierarchyInRows;
                _cboScale.SelectedIndex = lay.ScalingDivisor == 10000.0 ? 2 : (lay.ScalingDivisor == 1000.0 ? 1 : 0);
                _cboTheme.SelectedIndex = lay.Theme == ReportThemeStyle.EmeraldFinance ? 1 : (lay.Theme == ReportThemeStyle.MinimalAudit ? 2 : 0);
                _chkPlanningMode.Checked = binding.PlanningEditMode;

                List<string> infoLines = new List<string>();
                infoLines.Add("【数据源名称】 " + ds.Name);
                infoLines.Add("【数据源类型】 " + ds.SourceType);
                infoLines.Add("【底层记录数】 " + ds.Rows.Count);
                infoLines.Add("【工作表区域】 A" + binding.LastStartRow + ":" + ExcelSheetRenderer.ToA1(binding.LastEndRow, binding.LastEndCol));
                infoLines.Add("【工作流状态】 " + binding.WorkStatus);
                infoLines.Add("【锁定单元格】 " + binding.LockedSemanticKeys.Count + " 处");
                infoLines.Add("【待保存计划】 " + binding.UnsavedPlanningDeltaBySemanticKey.Count + " 处");
                infoLines.Add("【提示变量集】 大区=" + lay.Prompts.RegionFilter + " | 汇率=" + lay.Prompts.CurrencyLabel);
                infoLines.Add("");
                infoLines.Add("=== 数据治理与执行摘要 ===");
                for (int i = 0; i < ds.GovernanceLogs.Count; i++)
                {
                    infoLines.Add("• " + ds.GovernanceLogs[i]);
                }
                _txtInfoSummary.Text = string.Join("\r\n", infoLines.ToArray());
            }
            finally
            {
                _suppressEvents = false;
            }
        }
    }

    public static class NativeDialogs
    {
        public static bool ShowPromptsDialog(PromptVariableSet current, out PromptVariableSet updated)
        {
            bool dummyBroadcast;
            return ShowPromptsDialog(current, out updated, out dummyBroadcast);
        }

        public static bool ShowPromptsDialog(PromptVariableSet current, out PromptVariableSet updated, out bool broadcastToAllSheets)
        {
            updated = current.Clone();
            broadcastToAllSheets = false;
            Form dlg = CreateBaseForm("参数变量提示与变体管理 (Prompts & Variants)", 460, 415);

            Label l1 = new Label { Text = "1. 限定销售大区变量 (Region Prompt)：", Left = 18, Top = 18, Width = 260 };
            ComboBox cboRegion = new ComboBox { Left = 18, Top = 40, Width = 405, DropDownStyle = ComboBoxStyle.DropDown };
            cboRegion.Items.AddRange(new object[] { "ALL", "华东", "华南", "华北", "西南" });
            cboRegion.Text = current.RegionFilter;

            Label l2 = new Label { Text = "2. 起始会计期间 (如 2026-01，留空不限)：", Left = 18, Top = 74, Width = 260 };
            TextBox txtFrom = new TextBox { Left = 18, Top = 96, Width = 195, Text = current.PeriodFrom ?? "" };

            Label l3 = new Label { Text = "结束会计期间 (如 2026-03)：", Left = 228, Top = 74, Width = 195 };
            TextBox txtTo = new TextBox { Left = 228, Top = 96, Width = 195, Text = current.PeriodTo ?? "" };

            Label l4 = new Label { Text = "3. 报表折算币种口径 (Currency Conversion)：", Left = 18, Top = 130, Width = 280 };
            ComboBox cboCurr = new ComboBox { Left = 18, Top = 152, Width = 405, DropDownStyle = ComboBoxStyle.DropDownList };
            cboCurr.Items.AddRange(new object[] { "CNY 人民币本位币 (×1.00)", "USD 美元折算口径 (×0.14)", "EUR 欧元折算口径 (×0.13)" });
            cboCurr.SelectedIndex = Math.Abs(current.CurrencyFactor - 0.14) < 0.01 ? 1 : (Math.Abs(current.CurrencyFactor - 0.13) < 0.01 ? 2 : 0);

            Label l5 = new Label { Text = "4. 已保存提示变体 (Saved Variants)：", Left = 18, Top = 190, Width = 260 };
            ComboBox cboVariants = new ComboBox { Left = 18, Top = 212, Width = 285, DropDownStyle = ComboBoxStyle.DropDown };
            List<SavedPromptVariant> variants = PersistenceStore.LoadVariants();
            for (int i = 0; i < variants.Count; i++) cboVariants.Items.Add(variants[i].Name);

            Button btnSaveVar = new Button { Text = "保存变体", Left = 312, Top = 210, Width = 110, Height = 26 };
            btnSaveVar.Click += delegate
            {
                string vName = string.IsNullOrEmpty(cboVariants.Text) ? ("变体_" + DateTime.Now.ToString("HHmm")) : cboVariants.Text.Trim();
                PromptVariableSet snap = CollectPromptValues(cboRegion.Text, txtFrom.Text, txtTo.Text, cboCurr.SelectedIndex);
                variants.RemoveAll(delegate(SavedPromptVariant x) { return string.Equals(x.Name, vName, StringComparison.OrdinalIgnoreCase); });
                variants.Add(new SavedPromptVariant { Name = vName, Variables = snap, SavedAt = DateTime.Now.ToString("yyyy-MM-dd HH:mm") });
                PersistenceStore.SaveVariants(variants);
                if (!cboVariants.Items.Contains(vName)) cboVariants.Items.Add(vName);
                MessageBox.Show(dlg, "已保存提示变体：" + vName, "数棱智析", MessageBoxButtons.OK, MessageBoxIcon.Information);
            };

            cboVariants.SelectedIndexChanged += delegate
            {
                int idx = cboVariants.SelectedIndex;
                if (idx >= 0 && idx < variants.Count && variants[idx].Variables != null)
                {
                    PromptVariableSet v = variants[idx].Variables;
                    cboRegion.Text = v.RegionFilter;
                    txtFrom.Text = v.PeriodFrom;
                    txtTo.Text = v.PeriodTo;
                    cboCurr.SelectedIndex = Math.Abs(v.CurrencyFactor - 0.14) < 0.01 ? 1 : (Math.Abs(v.CurrencyFactor - 0.13) < 0.01 ? 2 : 0);
                }
            };

            CheckBox chkBroadcast = new CheckBox
            {
                Text = "跨Sheet联动：同步将此变量提示应用到当前工作簿所有数棱报表",
                Left = 18,
                Top = 252,
                Width = 410,
                ForeColor = Color.FromArgb(16, 124, 65)
            };

            Button btnOk = new Button { Text = "应用变量并刷新", DialogResult = DialogResult.OK, Left = 225, Top = 315, Width = 115, Height = 32, BackColor = Color.FromArgb(24, 90, 189), ForeColor = Color.White, FlatStyle = FlatStyle.Flat };
            Button btnCancel = new Button { Text = "取消", DialogResult = DialogResult.Cancel, Left = 348, Top = 315, Width = 75, Height = 32 };
            dlg.AcceptButton = btnOk;
            dlg.CancelButton = btnCancel;
            dlg.Controls.AddRange(new Control[] { l1, cboRegion, l2, txtFrom, l3, txtTo, l4, cboCurr, l5, cboVariants, btnSaveVar, chkBroadcast, btnOk, btnCancel });

            if (dlg.ShowDialog() == DialogResult.OK)
            {
                updated = CollectPromptValues(cboRegion.Text, txtFrom.Text, txtTo.Text, cboCurr.SelectedIndex);
                broadcastToAllSheets = chkBroadcast.Checked;
                return true;
            }
            return false;
        }

        public static bool ShowPickWorksheetDialog(List<string> sheetNames, string currentSheetName, out string pickedSheetName)
        {
            pickedSheetName = "";
            if (sheetNames == null || sheetNames.Count == 0) return false;
            Form dlg = CreateBaseForm("跨 Sheet 选取工作簿内任意工作表清洗透视", 420, 310);
            Label l = new Label { Text = "请选择要读取并执行智能格式清洗与多维透视的源工作表：", Left = 16, Top = 14, Width = 375 };
            ListBox lst = new ListBox { Left = 16, Top = 40, Width = 372, Height = 170 };
            for (int i = 0; i < sheetNames.Count; i++)
            {
                lst.Items.Add(sheetNames[i]);
                if (!string.Equals(sheetNames[i], currentSheetName, StringComparison.OrdinalIgnoreCase) && lst.SelectedIndex < 0)
                {
                    lst.SelectedIndex = i;
                }
            }
            if (lst.SelectedIndex < 0 && lst.Items.Count > 0) lst.SelectedIndex = 0;

            Button btnOk = new Button { Text = "治理并生成透视表", DialogResult = DialogResult.OK, Left = 195, Top = 222, Width = 120, Height = 32, BackColor = Color.FromArgb(24, 90, 189), ForeColor = Color.White, FlatStyle = FlatStyle.Flat };
            Button btnCancel = new Button { Text = "取消", DialogResult = DialogResult.Cancel, Left = 322, Top = 222, Width = 66, Height = 32 };
            dlg.Controls.AddRange(new Control[] { l, lst, btnOk, btnCancel });
            if (dlg.ShowDialog() == DialogResult.OK && lst.SelectedItem != null)
            {
                pickedSheetName = Convert.ToString(lst.SelectedItem);
                return true;
            }
            return false;
        }

        private static PromptVariableSet CollectPromptValues(string reg, string pFrom, string pTo, int currIdx)
        {
            return new PromptVariableSet
            {
                RegionFilter = string.IsNullOrEmpty(reg) ? "ALL" : reg.Trim(),
                PeriodFrom = (pFrom ?? "").Trim(),
                PeriodTo = (pTo ?? "").Trim(),
                CurrencyFactor = currIdx == 1 ? 0.14 : (currIdx == 2 ? 0.13 : 1.0),
                CurrencyLabel = currIdx == 1 ? "USD (×0.14)" : (currIdx == 2 ? "EUR (×0.13)" : "CNY (×1.00)")
            };
        }

        public static bool ShowMemberFilterDialog(
            AnalysisDataset ds,
            string defaultDimKey,
            Dictionary<string, HashSet<string>> existingAllowed,
            out string chosenDimKey,
            out HashSet<string> selectedMembers
        )
        {
            chosenDimKey = defaultDimKey;
            selectedMembers = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            Form dlg = CreateBaseForm("按成员过滤 (Filter by Member)", 430, 465);
            Label lblDim = new Label { Text = "选择过滤维度：", Left = 16, Top = 14, Width = 120 };
            ComboBox cboDim = new ComboBox { Left = 16, Top = 36, Width = 382, DropDownStyle = ComboBoxStyle.DropDownList };
            List<DataColumnDef> dims = new List<DataColumnDef>();
            int selIdx = 0;
            for (int i = 0; i < ds.Columns.Count; i++)
            {
                if (ds.Columns[i].Role != FieldSemanticRole.Measure)
                {
                    if (string.Equals(ds.Columns[i].Key, defaultDimKey, StringComparison.OrdinalIgnoreCase))
                        selIdx = dims.Count;
                    dims.Add(ds.Columns[i]);
                    cboDim.Items.Add(ds.Columns[i].DisplayName);
                }
            }
            if (dims.Count == 0) return false;

            Label lblSearch = new Label { Text = "搜索成员关键字：", Left = 16, Top = 70, Width = 120 };
            TextBox txtSearch = new TextBox { Left = 136, Top = 67, Width = 262 };
            CheckedListBox chkList = new CheckedListBox { Left = 16, Top = 98, Width = 382, Height = 260, CheckOnClick = true };

            List<string> allDimMembers = new List<string>();
            HashSet<string> workingChecked = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            bool updatingChecks = false;

            EventHandler applyFilterToChecklist = delegate
            {
                updatingChecks = true;
                try
                {
                    chkList.BeginUpdate();
                    chkList.Items.Clear();
                    string q = (txtSearch.Text ?? "").Trim();
                    for (int i = 0; i < allDimMembers.Count; i++)
                    {
                        string m = allDimMembers[i];
                        if (q.Length > 0 && m.IndexOf(q, StringComparison.OrdinalIgnoreCase) < 0) continue;
                        chkList.Items.Add(m, workingChecked.Contains(m));
                    }
                    chkList.EndUpdate();
                }
                finally { updatingChecks = false; }
            };

            EventHandler reloadMembers = delegate
            {
                allDimMembers.Clear();
                workingChecked.Clear();
                if (cboDim.SelectedIndex < 0) return;
                string dKey = dims[cboDim.SelectedIndex].Key;
                SortedSet<string> uniq = new SortedSet<string>(StringComparer.OrdinalIgnoreCase);
                for (int r = 0; r < ds.Rows.Count; r++)
                {
                    if (ds.Rows[r].ContainsKey(dKey) && ds.Rows[r][dKey] != null)
                        uniq.Add(Convert.ToString(ds.Rows[r][dKey]));
                }
                HashSet<string> curAllowed = null;
                if (existingAllowed != null) existingAllowed.TryGetValue(dKey, out curAllowed);
                foreach (string m in uniq)
                {
                    allDimMembers.Add(m);
                    if (curAllowed == null || curAllowed.Count == 0 || curAllowed.Contains(m))
                        workingChecked.Add(m);
                }
                applyFilterToChecklist(null, EventArgs.Empty);
            };

            chkList.ItemCheck += delegate(object s, ItemCheckEventArgs ev)
            {
                if (updatingChecks || ev.Index < 0 || ev.Index >= chkList.Items.Count) return;
                string m = Convert.ToString(chkList.Items[ev.Index]);
                if (ev.NewValue == CheckState.Checked) workingChecked.Add(m);
                else workingChecked.Remove(m);
            };
            txtSearch.TextChanged += applyFilterToChecklist;
            cboDim.SelectedIndexChanged += reloadMembers;
            cboDim.SelectedIndex = selIdx;
            reloadMembers(null, EventArgs.Empty);

            Button btnAll = new Button { Text = "全选可见", Left = 16, Top = 370, Width = 78, Height = 28 };
            btnAll.Click += delegate
            {
                updatingChecks = true;
                for (int i = 0; i < chkList.Items.Count; i++)
                {
                    chkList.SetItemChecked(i, true);
                    workingChecked.Add(Convert.ToString(chkList.Items[i]));
                }
                updatingChecks = false;
            };
            Button btnClear = new Button { Text = "全清可见", Left = 100, Top = 370, Width = 78, Height = 28 };
            btnClear.Click += delegate
            {
                updatingChecks = true;
                for (int i = 0; i < chkList.Items.Count; i++)
                {
                    chkList.SetItemChecked(i, false);
                    workingChecked.Remove(Convert.ToString(chkList.Items[i]));
                }
                updatingChecks = false;
            };

            Button btnOk = new Button { Text = "确定筛选", DialogResult = DialogResult.OK, Left = 235, Top = 370, Width = 90, Height = 30, BackColor = Color.FromArgb(24, 90, 189), ForeColor = Color.White, FlatStyle = FlatStyle.Flat };
            Button btnCancel = new Button { Text = "取消", DialogResult = DialogResult.Cancel, Left = 332, Top = 370, Width = 66, Height = 30 };
            dlg.Controls.AddRange(new Control[] { lblDim, cboDim, lblSearch, txtSearch, chkList, btnAll, btnClear, btnOk, btnCancel });

            if (dlg.ShowDialog() == DialogResult.OK && cboDim.SelectedIndex >= 0)
            {
                chosenDimKey = dims[cboDim.SelectedIndex].Key;
                if (workingChecked.Count < allDimMembers.Count)
                {
                    foreach (string m in workingChecked) selectedMembers.Add(m);
                }
                return true;
            }
            return false;
        }

        public static bool ShowMeasureFilterDialog(List<SelectedMeasureItem> measures, out MeasureFilterRule rule)
        {
            rule = null;
            if (measures == null || measures.Count == 0) return false;
            Form dlg = CreateBaseForm("按度量数值过滤 (Top N / 阈值筛选)", 400, 250);

            Label l1 = new Label { Text = "选择目标度量：", Left = 18, Top = 18, Width = 150 };
            ComboBox cboM = new ComboBox { Left = 18, Top = 40, Width = 345, DropDownStyle = ComboBoxStyle.DropDownList };
            for (int i = 0; i < measures.Count; i++) cboM.Items.Add(measures[i].Label);
            cboM.SelectedIndex = 0;

            Label l2 = new Label { Text = "条件运算符：", Left = 18, Top = 76, Width = 150 };
            ComboBox cboOp = new ComboBox { Left = 18, Top = 98, Width = 185, DropDownStyle = ComboBoxStyle.DropDownList };
            cboOp.Items.AddRange(new object[] { "前 N 名 (Top N)", "后 N 名 (Bottom N)", "大于等于 (>=)", "小于等于 (<=)" });
            cboOp.SelectedIndex = 0;

            Label l3 = new Label { Text = "数值 / 名次：", Left = 218, Top = 76, Width = 140 };
            TextBox txtVal = new TextBox { Left = 218, Top = 98, Width = 145, Text = "3" };

            Button btnOk = new Button { Text = "应用过滤", Left = 190, Top = 155, Width = 95, Height = 30, BackColor = Color.FromArgb(24, 90, 189), ForeColor = Color.White, FlatStyle = FlatStyle.Flat };
            Button btnCancel = new Button { Text = "取消", DialogResult = DialogResult.Cancel, Left = 293, Top = 155, Width = 70, Height = 30 };
            btnOk.Click += delegate
            {
                double vParsed;
                if (!double.TryParse(txtVal.Text.Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, out vParsed) || double.IsNaN(vParsed) || double.IsInfinity(vParsed))
                {
                    MessageBox.Show(dlg, "请输入有效的数值或排名整数。", "输入校验", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                if ((cboOp.SelectedIndex == 0 || cboOp.SelectedIndex == 1) && vParsed < 1)
                {
                    MessageBox.Show(dlg, "Top N / Bottom N 名次必须大于等于 1。", "输入校验", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                dlg.DialogResult = DialogResult.OK;
                dlg.Close();
            };
            dlg.Controls.AddRange(new Control[] { l1, cboM, l2, cboOp, l3, txtVal, btnOk, btnCancel });

            if (dlg.ShowDialog() == DialogResult.OK)
            {
                double v = 3;
                double.TryParse(txtVal.Text.Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, out v);
                MeasureFilterOp op = cboOp.SelectedIndex == 1 ? MeasureFilterOp.BottomN
                    : (cboOp.SelectedIndex == 2 ? MeasureFilterOp.GreaterOrEqual
                    : (cboOp.SelectedIndex == 3 ? MeasureFilterOp.LessOrEqual : MeasureFilterOp.TopN));
                rule = new MeasureFilterRule
                {
                    MeasureKey = measures[cboM.SelectedIndex].FieldKey,
                    Operator = op,
                    Value = v
                };
                return true;
            }
            return false;
        }

        public static bool ShowCustomCalcDialog(AnalysisDataset ds, out CustomCalculatedMeasure calc)
        {
            calc = null;
            List<DataColumnDef> mCols = new List<DataColumnDef>();
            for (int i = 0; i < ds.Columns.Count; i++)
            {
                if (ds.Columns[i].Role == FieldSemanticRole.Measure) mCols.Add(ds.Columns[i]);
            }
            if (mCols.Count == 0) return false;

            Form dlg = CreateBaseForm("新建自定义计算度量 (Add Calculation)", 460, 420);
            Label lName = new Label { Text = "计算列显示名称：", Left = 18, Top = 16, Width = 200 };
            TextBox txtName = new TextBox { Left = 18, Top = 38, Width = 405, Text = mCols.Count >= 2 ? (mCols[0].DisplayName + "-" + mCols[1].DisplayName + "差异") : "不含税净额" };

            Label lLeft = new Label { Text = "度量操作数 A 及聚合方式：", Left = 18, Top = 74, Width = 195 };
            ComboBox cboA = new ComboBox { Left = 18, Top = 96, Width = 135, DropDownStyle = ComboBoxStyle.DropDownList };
            for (int i = 0; i < mCols.Count; i++) cboA.Items.Add(mCols[i].DisplayName);
            cboA.SelectedIndex = 0;
            ComboBox cboAggA = new ComboBox { Left = 158, Top = 96, Width = 68, DropDownStyle = ComboBoxStyle.DropDownList };
            cboAggA.Items.AddRange(new object[] { "SUM", "AVG", "COUNT", "COUNT_DISTINCT", "MAX", "MIN" });
            cboAggA.SelectedIndex = 0;

            Label lOp = new Label { Text = "运算公式：", Left = 236, Top = 74, Width = 180 };
            ComboBox cboOp = new ComboBox { Left = 236, Top = 96, Width = 187, DropDownStyle = ComboBoxStyle.DropDownList };
            cboOp.Items.AddRange(new object[] { "相减 (A - B)", "偏差率 ((A - B) / |B|)", "相加 (A + B)", "相乘 (A × B)", "相除 (A ÷ B)" });
            cboOp.SelectedIndex = 0;

            CheckBox chkConst = new CheckBox { Text = "操作数 B 使用固定常数（如税率 1.13）", Left = 18, Top = 136, Width = 280, Checked = mCols.Count < 2 };
            ComboBox cboB = new ComboBox { Left = 18, Top = 162, Width = 135, DropDownStyle = ComboBoxStyle.DropDownList, Enabled = mCols.Count >= 2 };
            for (int i = 0; i < mCols.Count; i++) cboB.Items.Add(mCols[i].DisplayName);
            if (mCols.Count >= 2) cboB.SelectedIndex = 1; else cboB.SelectedIndex = 0;
            ComboBox cboAggB = new ComboBox { Left = 158, Top = 162, Width = 68, DropDownStyle = ComboBoxStyle.DropDownList, Enabled = mCols.Count >= 2 };
            cboAggB.Items.AddRange(new object[] { "SUM", "AVG", "COUNT", "COUNT_DISTINCT", "MAX", "MIN" });
            cboAggB.SelectedIndex = 0;

            TextBox txtConst = new TextBox { Left = 236, Top = 162, Width = 187, Text = "1.13", Enabled = mCols.Count < 2 };

            Label lPreview = new Label { Text = "实时计算公式与等价 SQL 预览：", Left = 18, Top = 200, Width = 300 };
            TextBox txtSqlPreview = new TextBox
            {
                Left = 18,
                Top = 222,
                Width = 405,
                Height = 82,
                Multiline = true,
                ReadOnly = true,
                BackColor = Color.FromArgb(15, 23, 42),
                ForeColor = Color.FromArgb(226, 232, 240),
                Font = new Font("Consolas", 8.5f)
            };

            EventHandler refreshCalcPreview = delegate
            {
                if (cboA.SelectedIndex < 0 || cboB.SelectedIndex < 0) return;
                double cvTmp = 1.0;
                double.TryParse(txtConst.Text.Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, out cvTmp);
                CalcOperator opTmp = CalcOperator.Subtract;
                if (cboOp.SelectedIndex == 1) opTmp = CalcOperator.PctVariance;
                else if (cboOp.SelectedIndex == 2) opTmp = CalcOperator.Add;
                else if (cboOp.SelectedIndex == 3) opTmp = CalcOperator.Multiply;
                else if (cboOp.SelectedIndex == 4) opTmp = CalcOperator.Divide;

                AggKind aggATmp = (AggKind)Enum.Parse(typeof(AggKind), Convert.ToString(cboAggA.SelectedItem ?? "SUM"));
                AggKind aggBTmp = (AggKind)Enum.Parse(typeof(AggKind), Convert.ToString(cboAggB.SelectedItem ?? "SUM"));
                CustomCalculatedMeasure tmpCalc = new CustomCalculatedMeasure
                {
                    Id = "preview",
                    Name = string.IsNullOrEmpty(txtName.Text.Trim()) ? "自定义计算" : txtName.Text.Trim(),
                    LeftMeasureKey = mCols[cboA.SelectedIndex].Key,
                    LeftAgg = aggATmp,
                    RightMeasureKey = mCols[cboB.SelectedIndex].Key,
                    RightAgg = aggBTmp,
                    UseConstantRight = chkConst.Checked,
                    ConstantRight = cvTmp,
                    Operator = opTmp
                };
                string fStr, sStr;
                FieldLogicExplainer.BuildCustomCalcFormulaAndSql(ds, tmpCalc, out fStr, out sStr);
                txtSqlPreview.Text = "公式: " + fStr + "\r\nSQL:  " + sStr + " AS `" + tmpCalc.Name + "`";
            };

            chkConst.CheckedChanged += delegate
            {
                cboB.Enabled = !chkConst.Checked;
                cboAggB.Enabled = !chkConst.Checked;
                txtConst.Enabled = chkConst.Checked;
                refreshCalcPreview(null, EventArgs.Empty);
            };
            txtName.TextChanged += refreshCalcPreview;
            cboA.SelectedIndexChanged += refreshCalcPreview;
            cboAggA.SelectedIndexChanged += refreshCalcPreview;
            cboOp.SelectedIndexChanged += refreshCalcPreview;
            cboB.SelectedIndexChanged += refreshCalcPreview;
            cboAggB.SelectedIndexChanged += refreshCalcPreview;
            txtConst.TextChanged += refreshCalcPreview;
            refreshCalcPreview(null, EventArgs.Empty);

            Button btnOk = new Button { Text = "添加计算列", DialogResult = DialogResult.OK, Left = 240, Top = 320, Width = 105, Height = 32, BackColor = Color.FromArgb(24, 90, 189), ForeColor = Color.White, FlatStyle = FlatStyle.Flat };
            Button btnCancel = new Button { Text = "取消", DialogResult = DialogResult.Cancel, Left = 352, Top = 320, Width = 71, Height = 32 };
            dlg.Controls.AddRange(new Control[] { lName, txtName, lLeft, cboA, cboAggA, lOp, cboOp, chkConst, cboB, cboAggB, txtConst, lPreview, txtSqlPreview, btnOk, btnCancel });

            if (dlg.ShowDialog() == DialogResult.OK)
            {
                double cv = 1.0;
                double.TryParse(txtConst.Text.Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, out cv);
                CalcOperator op = CalcOperator.Subtract;
                if (cboOp.SelectedIndex == 1) op = CalcOperator.PctVariance;
                else if (cboOp.SelectedIndex == 2) op = CalcOperator.Add;
                else if (cboOp.SelectedIndex == 3) op = CalcOperator.Multiply;
                else if (cboOp.SelectedIndex == 4) op = CalcOperator.Divide;

                calc = new CustomCalculatedMeasure
                {
                    Id = "calc_" + DateTime.Now.Ticks.ToString(),
                    Name = string.IsNullOrEmpty(txtName.Text.Trim()) ? "自定义计算" : txtName.Text.Trim(),
                    LeftMeasureKey = mCols[cboA.SelectedIndex].Key,
                    LeftAgg = (AggKind)Enum.Parse(typeof(AggKind), Convert.ToString(cboAggA.SelectedItem ?? "SUM")),
                    RightMeasureKey = mCols[cboB.SelectedIndex].Key,
                    RightAgg = (AggKind)Enum.Parse(typeof(AggKind), Convert.ToString(cboAggB.SelectedItem ?? "SUM")),
                    UseConstantRight = chkConst.Checked,
                    ConstantRight = cv,
                    Operator = op
                };
                return true;
            }
            return false;
        }

        public static bool ShowMysqlDialog(out AnalysisDataset loadedDataset)
        {
            loadedDataset = null;
            AiLlmConfig savedCfg = AiOfficeAndCrossSheetEngine.LoadLlmConfig();
            Form dlg = CreateBaseForm("连接 MySQL 实时数据库表 / 视图 (原生直连)", 460, 420);

            Label lHost = new Label { Text = "主机 (Host)：", Left = 16, Top = 16, Width = 120 };
            TextBox txtHost = new TextBox { Left = 16, Top = 36, Width = 270, Text = (savedCfg != null && !string.IsNullOrEmpty(savedCfg.MysqlHost)) ? savedCfg.MysqlHost : "127.0.0.1" };
            Label lPort = new Label { Text = "端口：", Left = 300, Top = 16, Width = 80 };
            TextBox txtPort = new TextBox { Left = 300, Top = 36, Width = 124, Text = (savedCfg != null && savedCfg.MysqlPort > 0) ? savedCfg.MysqlPort.ToString() : "3306" };

            Label lUser = new Label { Text = "账号 (User)：", Left = 16, Top = 68, Width = 120 };
            TextBox txtUser = new TextBox { Left = 16, Top = 88, Width = 195, Text = (savedCfg != null && !string.IsNullOrEmpty(savedCfg.MysqlUser)) ? savedCfg.MysqlUser : "root" };
            Label lPass = new Label { Text = "密码 (Password)：", Left = 225, Top = 68, Width = 140 };
            TextBox txtPass = new TextBox { Left = 225, Top = 88, Width = 199, PasswordChar = '●', Text = (savedCfg != null && savedCfg.MysqlPassword != null) ? savedCfg.MysqlPassword : "" };

            ComboBox cboDb = new ComboBox { Left = 16, Top = 160, Width = 408, DropDownStyle = ComboBoxStyle.DropDownList };
            ListBox lstObjs = new ListBox { Left = 16, Top = 192, Width = 408, Height = 132 };
            bool suppressDbChange = false;

            Button btnConn = new Button { Text = "登录并读取库表/视图列表", Left = 16, Top = 122, Width = 408, Height = 30, BackColor = Color.FromArgb(24, 90, 189), ForeColor = Color.White, FlatStyle = FlatStyle.Flat };
            btnConn.Click += delegate
            {
                try
                {
                    int port = 3306;
                    int.TryParse(txtPort.Text.Trim(), out port);
                    string defDb;
                    List<string> dbs;
                    List<string> objs = DataProvidersAndGovernance.ConnectGatewayMysqlAndListObjects(
                        txtHost.Text.Trim(), port, txtUser.Text.Trim(), txtPass.Text, out defDb, out dbs
                    );
                    suppressDbChange = true;
                    try
                    {
                        cboDb.Items.Clear();
                        for (int i = 0; i < dbs.Count; i++) cboDb.Items.Add(dbs[i]);
                        if (!string.IsNullOrEmpty(defDb) && cboDb.Items.Contains(defDb)) cboDb.SelectedItem = defDb;
                        else if (cboDb.Items.Count > 0) cboDb.SelectedIndex = 0;
                    }
                    finally
                    {
                        suppressDbChange = false;
                    }

                    lstObjs.Items.Clear();
                    for (int i = 0; i < objs.Count; i++) lstObjs.Items.Add(objs[i]);
                    if (lstObjs.Items.Count > 0) lstObjs.SelectedIndex = 0;
                }
                catch (Exception ex)
                {
                    MessageBox.Show(dlg, ex.Message, "MySQL 连接提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            };

            cboDb.SelectedIndexChanged += delegate
            {
                if (suppressDbChange || cboDb.SelectedItem == null) return;
                try
                {
                    int port = 3306;
                    int.TryParse(txtPort.Text.Trim(), out port);
                    string selectedDb = Convert.ToString(cboDb.SelectedItem);
                    List<string> objs = DataProvidersAndGovernance.ListMysqlObjectsForDatabase(
                        txtHost.Text.Trim(), port, txtUser.Text.Trim(), txtPass.Text, selectedDb
                    );
                    lstObjs.Items.Clear();
                    for (int i = 0; i < objs.Count; i++) lstObjs.Items.Add(objs[i]);
                    if (lstObjs.Items.Count > 0) lstObjs.SelectedIndex = 0;
                }
                catch (Exception ex)
                {
                    MessageBox.Show(dlg, ex.Message, "切换数据库失败", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            };

            Button btnLoad = new Button { Text = "载入选中表/视图到 Excel", Left = 220, Top = 336, Width = 130, Height = 32, BackColor = Color.FromArgb(16, 124, 65), ForeColor = Color.White, FlatStyle = FlatStyle.Flat };
            AnalysisDataset resultDs = null;
            EventHandler doLoad = delegate
            {
                if (cboDb.SelectedItem == null || lstObjs.SelectedItem == null)
                {
                    MessageBox.Show(dlg, "请先点击登录并选择要分析的数据表或视图。", "提示");
                    return;
                }
                try
                {
                    int port = 3306;
                    int.TryParse(txtPort.Text.Trim(), out port);
                    string rawItem = Convert.ToString(lstObjs.SelectedItem);
                    string objName = rawItem.Replace("[视图] ", "").Replace("[数据表] ", "").Trim();
                    resultDs = DataProvidersAndGovernance.LoadMysqlObjectDirectOrGateway(
                        txtHost.Text.Trim(), port, txtUser.Text.Trim(), txtPass.Text,
                        Convert.ToString(cboDb.SelectedItem), objName
                    );
                    dlg.DialogResult = DialogResult.OK;
                    dlg.Close();
                }
                catch (Exception ex)
                {
                    MessageBox.Show(dlg, ex.Message, "读取失败", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            };
            btnLoad.Click += doLoad;
            lstObjs.DoubleClick += doLoad;

            Button btnCancel = new Button { Text = "取消", DialogResult = DialogResult.Cancel, Left = 356, Top = 336, Width = 68, Height = 32 };
            dlg.Controls.AddRange(new Control[] { lHost, txtHost, lPort, txtPort, lUser, txtUser, lPass, txtPass, btnConn, cboDb, lstObjs, btnLoad, btnCancel });

            if (dlg.ShowDialog() == DialogResult.OK && resultDs != null)
            {
                loadedDataset = resultDs;
                return true;
            }
            return false;
        }

        public static bool ShowCommentInputDialog(string currentText, out string commentText)
        {
            commentText = "";
            Form dlg = CreateBaseForm("新建 / 编辑上下文语义批注", 400, 220);
            Label l = new Label { Text = "批注内容（将自动绑定至当前业务维度组合，排序或交换行列自动跟随）：", Left = 16, Top = 14, Width = 355, Height = 34 };
            TextBox txt = new TextBox { Left = 16, Top = 52, Width = 352, Height = 76, Multiline = true, Text = currentText ?? "" };
            Button btnOk = new Button { Text = "确定添加", DialogResult = DialogResult.OK, Left = 200, Top = 138, Width = 92, Height = 30, BackColor = Color.FromArgb(24, 90, 189), ForeColor = Color.White, FlatStyle = FlatStyle.Flat };
            Button btnCancel = new Button { Text = "取消", DialogResult = DialogResult.Cancel, Left = 298, Top = 138, Width = 70, Height = 30 };
            dlg.Controls.AddRange(new Control[] { l, txt, btnOk, btnCancel });
            if (dlg.ShowDialog() == DialogResult.OK && !string.IsNullOrEmpty(txt.Text.Trim()))
            {
                commentText = txt.Text.Trim();
                return true;
            }
            return false;
        }

        public static void ShowMessagesDialog(List<SystemLogMessage> logs)
        {
            Form dlg = CreateBaseForm("数棱智析 · 系统消息与数据治理审计日志", 620, 390);
            ListView lv = new ListView
            {
                Dock = DockStyle.Fill,
                View = View.Details,
                FullRowSelect = true,
                GridLines = true
            };
            lv.Columns.Add("时间", 85);
            lv.Columns.Add("级别", 65);
            lv.Columns.Add("模块", 95);
            lv.Columns.Add("详细说明", 345);

            for (int i = logs.Count - 1; i >= 0; i--)
            {
                SystemLogMessage m = logs[i];
                ListViewItem item = new ListViewItem(new string[]
                {
                    m.Timestamp.ToString("HH:mm:ss"),
                    m.Level,
                    m.Category,
                    m.Message
                });
                lv.Items.Add(item);
            }
            dlg.Controls.Add(lv);
            dlg.ShowDialog();
        }

        public static bool ShowAlertThresholdDialog(List<SelectedMeasureItem> measures, AlertThresholdRule current, out AlertThresholdRule updated)
        {
            updated = current != null ? current.Clone() : new AlertThresholdRule { Enabled = true, Name = "红绿灯绩效阈值预警", MeasureKey = "", BadBelowValue = 100000, GoodAboveValue = 250000 };
            Form dlg = CreateBaseForm("数棱智析 · 红绿灯阈值预警设置", 440, 305);

            Label l1 = new Label { Text = "1. 监控目标度量列（留空默认对全部度量生效）：", Left = 18, Top = 16, Width = 360 };
            ComboBox cboM = new ComboBox { Left = 18, Top = 38, Width = 385, DropDownStyle = ComboBoxStyle.DropDownList };
            cboM.Items.Add("(全部度量指标)");
            int selIdx = 0;
            if (measures != null)
            {
                for (int i = 0; i < measures.Count; i++)
                {
                    cboM.Items.Add(measures[i].Label);
                    if (string.Equals(measures[i].FieldKey, updated.MeasureKey, StringComparison.OrdinalIgnoreCase))
                        selIdx = i + 1;
                }
            }
            cboM.SelectedIndex = selIdx;

            Label lBad = new Label { Text = "2. 红灯危险下限（数值 ≤ 此阈值标红预警）：", Left = 18, Top = 78, Width = 320, ForeColor = Color.FromArgb(185, 28, 28) };
            TextBox txtBad = new TextBox { Left = 18, Top = 100, Width = 180, Text = updated.BadBelowValue.ToString(CultureInfo.InvariantCulture) };

            Label lGood = new Label { Text = "3. 绿灯优秀上限（数值 ≥ 此阈值标绿优秀）：", Left = 220, Top = 78, Width = 200, ForeColor = Color.FromArgb(21, 128, 61) };
            TextBox txtGood = new TextBox { Left = 220, Top = 100, Width = 183, Text = updated.GoodAboveValue.ToString(CultureInfo.InvariantCulture) };

            Label lMid = new Label { Text = "注：介于红灯下限与绿灯上限之间的单元格将自动标为黄灯关注；可在功能区、回退按钮或右键菜单随时停用。", Left = 18, Top = 138, Width = 388, Height = 40, ForeColor = Color.FromArgb(100, 116, 139) };

            Button btnClear = new Button { Text = "↺ 停用预警高亮", Left = 18, Top = 205, Width = 120, Height = 32 };
            bool cleared = false;
            btnClear.Click += delegate
            {
                cleared = true;
                dlg.DialogResult = DialogResult.OK;
                dlg.Close();
            };

            Button btnOk = new Button { Text = "启用红绿灯预警", DialogResult = DialogResult.OK, Left = 205, Top = 205, Width = 120, Height = 32, BackColor = Color.FromArgb(16, 124, 65), ForeColor = Color.White, FlatStyle = FlatStyle.Flat };
            Button btnCancel = new Button { Text = "取消", DialogResult = DialogResult.Cancel, Left = 333, Top = 205, Width = 70, Height = 32 };
            dlg.Controls.AddRange(new Control[] { l1, cboM, lBad, txtBad, lGood, txtGood, lMid, btnClear, btnOk, btnCancel });

            if (dlg.ShowDialog() == DialogResult.OK)
            {
                if (cleared)
                {
                    updated.Enabled = false;
                    return true;
                }
                double bVal = 0, gVal = 250000;
                double.TryParse(txtBad.Text.Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, out bVal);
                double.TryParse(txtGood.Text.Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, out gVal);
                updated.Enabled = true;
                updated.BadBelowValue = bVal;
                updated.GoodAboveValue = gVal;
                updated.MeasureKey = (cboM.SelectedIndex > 0 && measures != null && cboM.SelectedIndex - 1 < measures.Count)
                    ? measures[cboM.SelectedIndex - 1].FieldKey
                    : "";
                return true;
            }
            return false;
        }

        public static void ShowQueryPropertiesDialog(AnalysisDataset ds, SheetReportBinding binding, int undoDepth, int redoDepth)
        {
            if (ds == null || binding == null) return;
            Form dlg = CreateBaseForm("数棱智析 · 报表与数据源技术属性", 560, 420);
            TextBox txt = new TextBox
            {
                Dock = DockStyle.Fill,
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Vertical,
                BackColor = Color.FromArgb(15, 23, 42),
                ForeColor = Color.FromArgb(226, 232, 240),
                Font = new Font("Consolas", 9f)
            };
            LayoutSnapshot lay = binding.CurrentLayout;
            List<string> lines = new List<string>();
            lines.Add("=== 1. 数据源元数据 ===");
            lines.Add("数据集编码 (DatasetId): " + ds.DatasetId);
            lines.Add("模型名称              : " + ds.Name);
            lines.Add("数据源类型            : " + ds.SourceType + (!string.IsNullOrEmpty(ds.OriginSourceSheetName) ? (" (绑定源表: " + ds.OriginSourceSheetName + ")") : ""));
            lines.Add("绑定工作表 / CodeName : " + binding.SheetName + " (" + binding.SheetCodeName + ")");
            lines.Add("底层明细总行数        : " + ds.Rows.Count);
            lines.Add("");
            lines.Add("=== 2. 多维导航与显示控制状态 ===");
            lines.Add("行维度轴 (Rows)       : " + string.Join(" -> ", lay.RowDimensions.ToArray()));
            lines.Add("列维度轴 (Columns)    : " + (lay.ColDimensions.Count > 0 ? string.Join(" -> ", lay.ColDimensions.ToArray()) : "(无列维度)"));
            lines.Add("零值抑制              : " + lay.SuppressZeros);
            lines.Add("成员显示模式          : " + lay.MemberDisplay);
            lines.Add("数量级缩放因子        : ÷" + lay.ScalingDivisor);
            lines.Add("动态计算模式          : " + lay.DynamicCalc);
            lines.Add("当前生效筛选与条件    : " + (OlapAndPlanningEngine.BuildActiveFilterSummary(ds, lay) != "" ? OlapAndPlanningEngine.BuildActiveFilterSummary(ds, lay) : "(无限制)"));
            lines.Add("可回退步数 / 可重做步数: 回退=" + undoDepth + " / 重做=" + redoDepth);
            lines.Add("");
            lines.Add("=== 3. 字段语义与聚合定义 ===");
            for (int i = 0; i < ds.Columns.Count; i++)
            {
                DataColumnDef c = ds.Columns[i];
                lines.Add(string.Format("• [{0}] {1} ({2}) — 源字段: {3}", c.Role, c.DisplayName, c.Key, c.SourceColumnName ?? c.Key));
            }
            txt.Text = string.Join("\r\n", lines.ToArray());
            dlg.Controls.Add(txt);
            dlg.ShowDialog();
        }

        private static Form CreateBaseForm(string title, int width, int height)
        {
            return new Form
            {
                Text = title,
                Width = width,
                Height = height,
                StartPosition = FormStartPosition.CenterScreen,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                MaximizeBox = false,
                MinimizeBox = false,
                Font = new Font("Microsoft YaHei UI", 9f),
                BackColor = Color.White
            };
        }
    }
}
