using System;
using System.Collections.Generic;
using Excel = Microsoft.Office.Interop.Excel;

namespace DataPrism.ExcelAddin
{
    public class BoundSheetStateCopy
    {
        public string WorkbookSessionId;
        public string SheetName;
        public string SheetCodeName;
        public string DatasetId;
        public LayoutSnapshot InitialLayout;
        public LayoutSnapshot CurrentLayout;
        public bool PauseRefresh;
        public bool PlanningEditMode;
        public WorkStatusState WorkStatus;
        public HashSet<string> LockedSemanticKeys;
        public Dictionary<string, double> UnsavedPlanningDeltas;
        public Dictionary<string, double> SavedPlanningDeltas;
        public int LastStartRow;
        public int LastEndRow;
        public int LastEndCol;
        public int InitialPassiveEndRow;
        public int InitialPassiveEndCol;

        public static BoundSheetStateCopy FromBinding(SheetReportBinding b)
        {
            if (b == null) return null;
            return new BoundSheetStateCopy
            {
                WorkbookSessionId = b.WorkbookSessionId,
                SheetName = b.SheetName,
                SheetCodeName = b.SheetCodeName,
                DatasetId = b.DatasetId,
                InitialLayout = b.InitialLayout != null ? b.InitialLayout.Clone() : null,
                CurrentLayout = b.CurrentLayout != null ? b.CurrentLayout.Clone() : new LayoutSnapshot(),
                PauseRefresh = b.PauseRefresh,
                PlanningEditMode = b.PlanningEditMode,
                WorkStatus = b.WorkStatus,
                LockedSemanticKeys = new HashSet<string>(b.LockedSemanticKeys, StringComparer.OrdinalIgnoreCase),
                UnsavedPlanningDeltas = new Dictionary<string, double>(b.UnsavedPlanningDeltaBySemanticKey, StringComparer.OrdinalIgnoreCase),
                SavedPlanningDeltas = new Dictionary<string, double>(b.SavedPlanningDeltaBySemanticKey, StringComparer.OrdinalIgnoreCase),
                LastStartRow = b.LastStartRow,
                LastEndRow = b.LastEndRow,
                LastEndCol = b.LastEndCol,
                InitialPassiveEndRow = b.InitialPassiveEndRow,
                InitialPassiveEndCol = b.InitialPassiveEndCol
            };
        }

        public SheetReportBinding ToBinding()
        {
            SheetReportBinding b = new SheetReportBinding
            {
                WorkbookSessionId = WorkbookSessionId,
                SheetName = SheetName,
                SheetCodeName = SheetCodeName,
                DatasetId = DatasetId,
                InitialLayout = InitialLayout != null ? InitialLayout.Clone() : null,
                CurrentLayout = CurrentLayout != null ? CurrentLayout.Clone() : new LayoutSnapshot(),
                PauseRefresh = PauseRefresh,
                PlanningEditMode = PlanningEditMode,
                WorkStatus = WorkStatus,
                LastStartRow = LastStartRow,
                LastEndRow = LastEndRow,
                LastEndCol = LastEndCol,
                InitialPassiveEndRow = InitialPassiveEndRow,
                InitialPassiveEndCol = InitialPassiveEndCol
            };
            if (LockedSemanticKeys != null)
            {
                foreach (string k in LockedSemanticKeys) b.LockedSemanticKeys.Add(k);
            }
            if (UnsavedPlanningDeltas != null)
            {
                foreach (KeyValuePair<string, double> kv in UnsavedPlanningDeltas) b.UnsavedPlanningDeltaBySemanticKey[kv.Key] = kv.Value;
            }
            if (SavedPlanningDeltas != null)
            {
                foreach (KeyValuePair<string, double> kv in SavedPlanningDeltas) b.SavedPlanningDeltaBySemanticKey[kv.Key] = kv.Value;
            }
            return b;
        }
    }

    public class CellStyleEntry
    {
        public int RelRow; // 1-based within captured range
        public int RelCol; // 1-based within captured range
        public bool HasInteriorFill;
        public int InteriorColor;
        public int FontColor;
        public bool FontBold;
        public bool FontItalic;
        public bool FontUnderline;
        public double FontSize;
        public int HorizontalAlignment;
        public string NumberFormat;
        public string CommentText;
    }

    public class RawSheetSnapshot
    {
        public string SheetName;
        public bool WasBlank;
        public int StartRow;
        public int StartCol;
        public int RowCount;
        public int ColCount;
        public bool WasTruncated;
        public object singleFormulaOrVal;
        public object[,] FormulasMatrix;
        public string[] ColNumberFormats;
        public List<CellStyleEntry> StyledCells = new List<CellStyleEntry>();
        public int ChartCount;

        public static RawSheetSnapshot Capture(Excel.Worksheet ws, bool includeCellStyles)
        {
            if (ws == null) return null;
            RawSheetSnapshot snap = new RawSheetSnapshot { SheetName = ws.Name };
            try
            {
                Excel.ChartObjects charts = (Excel.ChartObjects)ws.ChartObjects(Type.Missing);
                snap.ChartCount = charts != null ? charts.Count : 0;
            }
            catch { snap.ChartCount = 0; }

            Excel.Range used = ws.UsedRange;
            if (used == null)
            {
                snap.WasBlank = true;
                return snap;
            }

            int totalR = used.Rows.Count;
            int totalC = used.Columns.Count;
            long cellBudget = (long)totalR * (long)totalC;
            bool truncated = cellBudget > 250000L;
            int rCnt = truncated ? Math.Min(totalR, 5000) : totalR;
            int cCnt = truncated ? Math.Min(totalC, 50) : totalC;
            snap.WasTruncated = truncated || (rCnt < totalR) || (cCnt < totalC);
            if (rCnt == 1 && cCnt == 1 && used.Value2 == null && Convert.ToString(used.Formula ?? "") == "")
            {
                snap.WasBlank = true;
                return snap;
            }

            snap.WasBlank = false;
            snap.StartRow = used.Row;
            snap.StartCol = used.Column;
            snap.RowCount = rCnt;
            snap.ColCount = cCnt;

            Excel.Range capRange = ws.Range[
                ExcelSheetRenderer.ToA1(snap.StartRow, snap.StartCol),
                ExcelSheetRenderer.ToA1(snap.StartRow + rCnt - 1, snap.StartCol + cCnt - 1)
            ];

            object rawF = capRange.Formula;
            if (rawF is object[,])
            {
                snap.FormulasMatrix = (object[,])rawF;
            }
            else
            {
                snap.singleFormulaOrVal = rawF;
            }

            snap.ColNumberFormats = new string[cCnt];
            for (int c = 1; c <= cCnt; c++)
            {
                try
                {
                    Excel.Range sampleCell = (Excel.Range)ws.Cells[snap.StartRow + Math.Min(1, rCnt - 1), snap.StartCol + c - 1];
                    snap.ColNumberFormats[c - 1] = Convert.ToString(sampleCell.NumberFormat ?? "General");
                }
                catch { snap.ColNumberFormats[c - 1] = "General"; }
            }

            if (includeCellStyles && cCnt <= 40)
            {
                Dictionary<string, string> commentByAddr = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                HashSet<int> commentRows = new HashSet<int>();
                try
                {
                    Excel.Comments cmts = ws.Comments;
                    if (cmts != null && cmts.Count > 0)
                    {
                        foreach (Excel.Comment cm in cmts)
                        {
                            try
                            {
                                Excel.Range pCell = cm.Parent as Excel.Range;
                                if (pCell != null && pCell.Row >= snap.StartRow && pCell.Row < snap.StartRow + rCnt &&
                                    pCell.Column >= snap.StartCol && pCell.Column < snap.StartCol + cCnt)
                                {
                                    string key = pCell.Row + ":" + pCell.Column;
                                    commentByAddr[key] = cm.Text(Type.Missing, Type.Missing, Type.Missing);
                                    commentRows.Add(pCell.Row - snap.StartRow + 1);
                                }
                            }
                            catch { }
                        }
                    }
                }
                catch { }

                string firstColLet = ExcelSheetRenderer.ColIndexToLetters(snap.StartCol);
                string lastColLet = ExcelSheetRenderer.ColIndexToLetters(snap.StartCol + cCnt - 1);

                for (int r = 1; r <= rCnt; r++)
                {
                    if (rCnt > 120 && r > 2 && !commentRows.Contains(r)) continue;
                    int absR = snap.StartRow + r - 1;
                    // Fast row-level precheck: skip plain unstyled data rows (> row 2) in 3 COM calls instead of 25*8=200 COM calls!
                    if (r > 2 && commentByAddr.Count == 0)
                    {
                        try
                        {
                            Excel.Range rowRng = ws.Range[firstColLet + absR, lastColLet + absR];
                            object rBgIdx = rowRng.Interior.ColorIndex;
                            object rFc = rowRng.Font.Color;
                            object rBold = rowRng.Font.Bold;
                            object rItalic = rowRng.Font.Italic;
                            bool uniformNoFill = (rBgIdx != null && rBgIdx != DBNull.Value && (Convert.ToInt32(rBgIdx) == -4142 || Convert.ToInt32(rBgIdx) == 0));
                            bool uniformBlack = (rFc != null && rFc != DBNull.Value && Convert.ToInt32(rFc) == 0);
                            bool uniformNotBold = (rBold is bool && !(bool)rBold);
                            bool uniformNotItalic = (rItalic is bool && !(bool)rItalic);
                            if (uniformNoFill && uniformBlack && uniformNotBold && uniformNotItalic)
                            {
                                continue;
                            }
                        }
                        catch { }
                    }

                    for (int c = 1; c <= cCnt; c++)
                    {
                        try
                        {
                            int absC = snap.StartCol + c - 1;
                            string cmtTxt = null;
                            commentByAddr.TryGetValue(absR + ":" + absC, out cmtTxt);

                            Excel.Range cell = (Excel.Range)ws.Cells[absR, absC];
                            int bgIdx = -4142;
                            try { bgIdx = Convert.ToInt32(cell.Interior.ColorIndex); } catch { }
                            bool hasFill = (bgIdx != -4142 && bgIdx != 0);
                            int bg = hasFill ? Convert.ToInt32(cell.Interior.Color) : 16777215;
                            int fc = Convert.ToInt32(cell.Font.Color);
                            bool bold = cell.Font.Bold is bool && (bool)cell.Font.Bold;
                            bool italic = cell.Font.Italic is bool && (bool)cell.Font.Italic;
                            int ulVal = -4142;
                            try { ulVal = Convert.ToInt32(cell.Font.Underline); } catch { }
                            bool underline = (ulVal != -4142 && ulVal != 0);
                            double fSize = 10.0;
                            try { if (cell.Font.Size != null && cell.Font.Size != DBNull.Value) fSize = Convert.ToDouble(cell.Font.Size); } catch { }
                            int hAlign = -4105;
                            try { if (cell.HorizontalAlignment != null && cell.HorizontalAlignment != DBNull.Value) hAlign = Convert.ToInt32(cell.HorizontalAlignment); } catch { }

                            if (r <= 2 || !string.IsNullOrEmpty(cmtTxt) || hasFill || fc != 0 || bold || italic || underline || Math.Abs(fSize - 10.0) > 0.2 || hAlign != -4105)
                            {
                                snap.StyledCells.Add(new CellStyleEntry
                                {
                                    RelRow = r,
                                    RelCol = c,
                                    HasInteriorFill = hasFill,
                                    InteriorColor = bg,
                                    FontColor = fc,
                                    FontBold = bold,
                                    FontItalic = italic,
                                    FontUnderline = underline,
                                    FontSize = fSize,
                                    HorizontalAlignment = hAlign,
                                    NumberFormat = Convert.ToString(cell.NumberFormat ?? ""),
                                    CommentText = cmtTxt
                                });
                            }
                        }
                        catch { }
                    }
                }
            }
            return snap;
        }

        public void RestoreToWorksheet(Excel.Worksheet ws)
        {
            if (ws == null) return;
            try
            {
                // Remove any newly inserted ChartObjects beyond ChartCount
                Excel.ChartObjects charts = (Excel.ChartObjects)ws.ChartObjects(Type.Missing);
                if (charts != null)
                {
                    for (int i = charts.Count; i > ChartCount; i--)
                    {
                        try { ((Excel.ChartObject)charts.Item(i)).Delete(); } catch { }
                    }
                }
            }
            catch { }

            try { if (ws.AutoFilterMode) ws.AutoFilterMode = false; } catch { }
            int clearEndRow = StartRow + Math.Max(1, RowCount) - 1;
            int clearEndCol = StartCol + Math.Max(1, ColCount) - 1;
            try
            {
                Excel.Range curUsed = ws.UsedRange;
                if (curUsed != null)
                {
                    int curR = curUsed.Row + curUsed.Rows.Count - 1;
                    int curC = curUsed.Column + curUsed.Columns.Count - 1;
                    if (WasBlank)
                    {
                        curUsed.ClearComments();
                        curUsed.Clear();
                        return;
                    }
                    if (!WasTruncated)
                    {
                        clearEndRow = Math.Max(clearEndRow, curR);
                        clearEndCol = Math.Max(clearEndCol, curC);
                    }
                }
            }
            catch { }

            if (WasBlank) return;

            Excel.Range clearBox = ws.Range[
                ExcelSheetRenderer.ToA1(WasTruncated ? Math.Max(1, StartRow) : 1, WasTruncated ? Math.Max(1, StartCol) : 1),
                ExcelSheetRenderer.ToA1(clearEndRow, clearEndCol)
            ];
            try
            {
                clearBox.ClearComments();
                clearBox.Clear();
            }
            finally
            {
                try { System.Runtime.InteropServices.Marshal.ReleaseComObject(clearBox); } catch { }
            }

            for (int c = 1; c <= ColCount; c++)
            {
                if (ColNumberFormats != null && c - 1 < ColNumberFormats.Length && !string.IsNullOrEmpty(ColNumberFormats[c - 1]) && ColNumberFormats[c - 1] != "General")
                {
                    try
                    {
                        Excel.Range colRng = ws.Range[
                            ExcelSheetRenderer.ToA1(StartRow + Math.Min(1, RowCount - 1), StartCol + c - 1),
                            ExcelSheetRenderer.ToA1(StartRow + RowCount - 1, StartCol + c - 1)
                        ];
                        colRng.NumberFormat = ColNumberFormats[c - 1];
                    }
                    catch { }
                }
            }

            Excel.Range dest = ws.Range[
                ExcelSheetRenderer.ToA1(StartRow, StartCol),
                ExcelSheetRenderer.ToA1(StartRow + RowCount - 1, StartCol + ColCount - 1)
            ];
            if (FormulasMatrix != null)
            {
                dest.Formula = FormulasMatrix;
            }
            else
            {
                dest.Formula = singleFormulaOrVal;
            }

            dest.Font.Name = "Microsoft YaHei UI";
            dest.Font.Size = 10;
            if (RowCount > 1 || ColCount > 1)
            {
                dest.Borders.LineStyle = Excel.XlLineStyle.xlContinuous;
                dest.Borders.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.FromArgb(203, 213, 225));
            }

            for (int i = 0; i < StyledCells.Count; i++)
            {
                CellStyleEntry st = StyledCells[i];
                try
                {
                    Excel.Range c = (Excel.Range)ws.Cells[StartRow + st.RelRow - 1, StartCol + st.RelCol - 1];
                    if (st.HasInteriorFill) c.Interior.Color = st.InteriorColor;
                    c.Font.Color = st.FontColor;
                    c.Font.Bold = st.FontBold;
                    if (st.FontItalic) c.Font.Italic = true;
                    if (st.FontUnderline) c.Font.Underline = Excel.XlUnderlineStyle.xlUnderlineStyleSingle;
                    if (st.FontSize > 4 && Math.Abs(st.FontSize - 10.0) > 0.2) c.Font.Size = st.FontSize;
                    if (st.HorizontalAlignment != -4105 && st.HorizontalAlignment != 0) c.HorizontalAlignment = st.HorizontalAlignment;
                    if (!string.IsNullOrEmpty(st.NumberFormat)) c.NumberFormat = st.NumberFormat;
                    if (!string.IsNullOrEmpty(st.CommentText))
                    {
                        AiOfficeAndCrossSheetEngine.AttachHoverLogicComment(c, st.CommentText);
                    }
                }
                catch { }
            }
            ws.Columns.AutoFit();
        }
    }

    public class UniversalWorkbookState
    {
        public string WorkbookKey;
        public string ActionDescription;
        public string ActiveSheetName;
        public bool FreezePanes;
        public int SplitRow;
        public int SplitColumn;
        public List<string> SheetOrder = new List<string>();
        public Dictionary<string, BoundSheetStateCopy> BoundSheets = new Dictionary<string, BoundSheetStateCopy>(StringComparer.OrdinalIgnoreCase);
        public Dictionary<string, RawSheetSnapshot> RawSheets = new Dictionary<string, RawSheetSnapshot>(StringComparer.OrdinalIgnoreCase);
        public Dictionary<string, SemanticCommentEntry> Comments = new Dictionary<string, SemanticCommentEntry>(StringComparer.OrdinalIgnoreCase);
    }

    public class UniversalUndoManager
    {
        private readonly Stack<UniversalWorkbookState> _undoStack = new Stack<UniversalWorkbookState>();
        private readonly Stack<UniversalWorkbookState> _redoStack = new Stack<UniversalWorkbookState>();
        private const int MaxDepth = 30;

        public int UndoCount { get { return _undoStack.Count; } }
        public int RedoCount { get { return _redoStack.Count; } }

        public string PeekUndoTitle()
        {
            return _undoStack.Count > 0 ? _undoStack.Peek().ActionDescription : "";
        }

        public UniversalWorkbookState CaptureState(
            Excel.Application app,
            Dictionary<string, SheetReportBinding> bindingsBySheet,
            Dictionary<string, SemanticCommentEntry> commentsMap,
            string actionDesc,
            bool captureRawSheetsInWorkbook
        )
        {
            return CaptureStateForWorkbook(
                app,
                (app != null && app.Workbooks.Count > 0) ? app.ActiveWorkbook : null,
                "",
                bindingsBySheet,
                commentsMap,
                actionDesc,
                captureRawSheetsInWorkbook
            );
        }

        public UniversalWorkbookState CaptureStateForWorkbook(
            Excel.Application app,
            Excel.Workbook wb,
            string workbookKey,
            Dictionary<string, SheetReportBinding> bindingsBySheet,
            Dictionary<string, SemanticCommentEntry> commentsMap,
            string actionDesc,
            bool captureRawSheetsInWorkbook
        )
        {
            UniversalWorkbookState st = new UniversalWorkbookState
            {
                WorkbookKey = workbookKey ?? "",
                ActionDescription = actionDesc ?? "操作"
            };
            if (commentsMap != null)
            {
                foreach (KeyValuePair<string, SemanticCommentEntry> kv in commentsMap)
                {
                    st.Comments[kv.Key] = new SemanticCommentEntry
                    {
                        SemanticKey = kv.Value.SemanticKey,
                        DatasetId = kv.Value.DatasetId,
                        RowKey = kv.Value.RowKey,
                        ColKey = kv.Value.ColKey,
                        MeasureKey = kv.Value.MeasureKey,
                        Author = kv.Value.Author,
                        UpdatedAt = kv.Value.UpdatedAt,
                        Text = kv.Value.Text
                    };
                }
            }

            if (bindingsBySheet != null)
            {
                foreach (KeyValuePair<string, SheetReportBinding> kv in bindingsBySheet)
                {
                    if (kv.Value != null && !kv.Value.IsPassiveDetailBinding)
                    {
                        st.BoundSheets[kv.Key] = BoundSheetStateCopy.FromBinding(kv.Value);
                    }
                }
            }

            if (app != null && wb != null)
            {
                Excel.Worksheet activeWs = app.ActiveSheet as Excel.Worksheet;
                if (activeWs != null && object.ReferenceEquals(activeWs.Parent, wb))
                {
                    st.ActiveSheetName = activeWs.Name;
                }
                else
                {
                    st.ActiveSheetName = wb.Worksheets.Count > 0 ? ((Excel.Worksheet)wb.Worksheets[1]).Name : "";
                }

                if (app.ActiveWindow != null && app.ActiveWorkbook != null && object.ReferenceEquals(app.ActiveWorkbook, wb))
                {
                    try
                    {
                        st.FreezePanes = app.ActiveWindow.FreezePanes;
                        st.SplitRow = app.ActiveWindow.SplitRow;
                        st.SplitColumn = app.ActiveWindow.SplitColumn;
                    }
                    catch { }
                }

                foreach (Excel.Worksheet ws in wb.Worksheets)
                {
                    st.SheetOrder.Add(ws.Name);
                    bool isBound = st.BoundSheets.ContainsKey(ws.Name);
                    bool isActiveSheet = activeWs != null && string.Equals(ws.Name, activeWs.Name, StringComparison.OrdinalIgnoreCase);
                    if (!isBound && (captureRawSheetsInWorkbook || isActiveSheet))
                    {
                        RawSheetSnapshot rawSnap = RawSheetSnapshot.Capture(ws, isActiveSheet || wb.Worksheets.Count <= 3);
                        if (rawSnap != null) st.RawSheets[ws.Name] = rawSnap;
                    }
                }
            }
            return st;
        }

        public void RecordBeforeAction(
            Excel.Application app,
            Dictionary<string, SheetReportBinding> bindingsBySheet,
            Dictionary<string, SemanticCommentEntry> commentsMap,
            string actionDesc,
            bool captureAllRawSheets
        )
        {
            RecordBeforeActionForWorkbook(
                app,
                (app != null && app.Workbooks.Count > 0) ? app.ActiveWorkbook : null,
                "",
                bindingsBySheet,
                commentsMap,
                actionDesc,
                captureAllRawSheets
            );
        }

        public void RecordBeforeActionForWorkbook(
            Excel.Application app,
            Excel.Workbook wb,
            string workbookKey,
            Dictionary<string, SheetReportBinding> bindingsBySheet,
            Dictionary<string, SemanticCommentEntry> commentsMap,
            string actionDesc,
            bool captureAllRawSheets
        )
        {
            UniversalWorkbookState snap = CaptureStateForWorkbook(app, wb, workbookKey, bindingsBySheet, commentsMap, actionDesc, captureAllRawSheets);
            PushBounded(_undoStack, snap);
            _redoStack.Clear();
        }

        public UniversalWorkbookState PopUndoAndPushRedo(
            Excel.Application app,
            Dictionary<string, SheetReportBinding> bindingsBySheet,
            Dictionary<string, SemanticCommentEntry> commentsMap
        )
        {
            return PopUndoAndPushRedoForWorkbook(app, (app != null && app.Workbooks.Count > 0) ? app.ActiveWorkbook : null, "", bindingsBySheet, commentsMap);
        }

        public UniversalWorkbookState PopUndoAndPushRedoForWorkbook(
            Excel.Application app,
            Excel.Workbook wb,
            string workbookKey,
            Dictionary<string, SheetReportBinding> bindingsBySheet,
            Dictionary<string, SemanticCommentEntry> commentsMap
        )
        {
            if (_undoStack.Count == 0) return null;
            UniversalWorkbookState prev = _undoStack.Pop();
            UniversalWorkbookState currentForRedo = CaptureStateForWorkbook(app, wb, workbookKey, bindingsBySheet, commentsMap, prev.ActionDescription, true);
            PushBounded(_redoStack, currentForRedo);
            return prev;
        }

        public UniversalWorkbookState PopRedoAndPushUndo(
            Excel.Application app,
            Dictionary<string, SheetReportBinding> bindingsBySheet,
            Dictionary<string, SemanticCommentEntry> commentsMap
        )
        {
            return PopRedoAndPushUndoForWorkbook(app, (app != null && app.Workbooks.Count > 0) ? app.ActiveWorkbook : null, "", bindingsBySheet, commentsMap);
        }

        public UniversalWorkbookState PopRedoAndPushUndoForWorkbook(
            Excel.Application app,
            Excel.Workbook wb,
            string workbookKey,
            Dictionary<string, SheetReportBinding> bindingsBySheet,
            Dictionary<string, SemanticCommentEntry> commentsMap
        )
        {
            if (_redoStack.Count == 0) return null;
            UniversalWorkbookState next = _redoStack.Pop();
            UniversalWorkbookState currentForUndo = CaptureStateForWorkbook(app, wb, workbookKey, bindingsBySheet, commentsMap, next.ActionDescription, true);
            PushBounded(_undoStack, currentForUndo);
            return next;
        }

        private static void PushBounded(Stack<UniversalWorkbookState> stack, UniversalWorkbookState item)
        {
            if (stack.Count >= MaxDepth)
            {
                UniversalWorkbookState[] arr = stack.ToArray();
                stack.Clear();
                for (int i = Math.Min(arr.Length - 1, MaxDepth - 2); i >= 0; i--)
                {
                    stack.Push(arr[i]);
                }
            }
            stack.Push(item);
        }
    }
}
