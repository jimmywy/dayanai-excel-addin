using System;
using System.Collections.Generic;
using System.Drawing;
using System.Text;
using Excel = Microsoft.Office.Interop.Excel;

namespace DataPrism.ExcelAddin
{
    public static class ExcelSheetRenderer
    {
        public static string ColIndexToLetters(int oneBasedCol)
        {
            int c = oneBasedCol;
            StringBuilder sb = new StringBuilder();
            while (c > 0)
            {
                int rem = (c - 1) % 26;
                sb.Insert(0, (char)('A' + rem));
                c = (c - 1) / 26;
            }
            return sb.ToString();
        }

        public static string ToA1(int oneBasedRow, int oneBasedCol)
        {
            return ColIndexToLetters(oneBasedCol) + oneBasedRow.ToString();
        }

        public static void RenderGridToWorksheet(
            Excel.Worksheet ws,
            ComputedGridResult computed,
            SheetReportBinding binding,
            Dictionary<string, SemanticCommentEntry> commentsMap
        )
        {
            Excel.Application app = ws.Application;
            bool prevUpdating = app.ScreenUpdating;
            bool prevAlerts = app.DisplayAlerts;
            app.ScreenUpdating = false;
            app.DisplayAlerts = false;

            try
            {
                // Incremental clear strictly bounded to plugin-owned region (plus one-time raw tail when transitioning passive -> pivot)
                // NEVER wipe unrelated adjacent user notes/formulas (e.g. Z5) outside the report bounds!
                int prevRows = Math.Max(binding.LastEndRow, binding.InitialPassiveEndRow);
                int prevCols = Math.Max(binding.LastEndCol, binding.InitialPassiveEndCol);
                int clearRows = Math.Max(Math.Max(prevRows, 1), computed.GridStartRow + computed.RowCount + 2);
                int clearCols = Math.Max(Math.Max(prevCols, 1), computed.ColCount);
                binding.InitialPassiveEndRow = 0;
                binding.InitialPassiveEndCol = 0;

                Excel.Range clearRange = ws.Range[ToA1(1, 1), ToA1(clearRows, clearCols)];
                try
                {
                    clearRange.ClearComments();
                    clearRange.Clear();
                }
                finally
                {
                    try { System.Runtime.InteropServices.Marshal.ReleaseComObject(clearRange); } catch { }
                }

                binding.SystemLogicCommentCells.Clear();

                // Title & Status Banner (Rows 1..2)
                Color titleBg, hdrBg, hdrFg, totalBg;
                GetThemeColors(binding.CurrentLayout.Theme, out titleBg, out hdrBg, out hdrFg, out totalBg);

                Excel.Range titleCell = (Excel.Range)ws.Cells[1, 1];
                titleCell.Value2 = "数棱智析 DataPrism · " + computed.TitleLine;
                titleCell.Font.Name = "Microsoft YaHei UI";
                titleCell.Font.Size = 13;
                titleCell.Font.Bold = true;
                titleCell.Font.Color = ColorTranslator.ToOle(titleBg);

                Excel.Range subCell = (Excel.Range)ws.Cells[2, 1];
                subCell.Value2 = computed.SubtitleLine;
                subCell.Font.Name = "Microsoft YaHei UI";
                subCell.Font.Size = 9.5;
                if (binding.CurrentLayout.ShowActiveFilterBanner && !string.IsNullOrEmpty(computed.ActiveFilterSummary))
                {
                    subCell.Font.Color = ColorTranslator.ToOle(Color.FromArgb(146, 64, 14));
                    subCell.Font.Bold = true;
                    ws.Range[ToA1(2, 1), ToA1(2, Math.Max(4, computed.ColCount))].Interior.Color = ColorTranslator.ToOle(Color.FromArgb(254, 243, 199));
                }
                else
                {
                    subCell.Font.Color = ColorTranslator.ToOle(Color.FromArgb(100, 116, 139));
                }

                int startRow = computed.GridStartRow;
                int rows = computed.RowCount;
                int cols = computed.ColCount;

                // Pre-format Identifier columns as "@" BEFORE writing Value2 so 18-digit numbers never turn into E+17!
                for (int c = 0; c < cols; c++)
                {
                    bool anyTextId = false;
                    for (int r = computed.HeaderRowCount; r < rows; r++)
                    {
                        if (computed.Grid[r, c] != null && computed.Grid[r, c].IsTextIdentifier)
                        {
                            anyTextId = true;
                            break;
                        }
                    }
                    if (anyTextId)
                    {
                        Excel.Range idColRange = ws.Range[
                            ToA1(startRow + computed.HeaderRowCount, c + 1),
                            ToA1(startRow + rows - 1, c + 1)
                        ];
                        idColRange.NumberFormat = "@";
                    }
                }

                // Prepare bulk 2D Value2 matrix
                object[,] valuesMatrix = new object[rows, cols];
                binding.RenderedCellsByA1.Clear();

                for (int r = 0; r < rows; r++)
                {
                    for (int c = 0; c < cols; c++)
                    {
                        ComputedGridCell cell = computed.Grid[r, c];
                        if (cell == null) continue;

                        int sheetR = startRow + r;
                        int sheetC = c + 1;
                        string a1 = ToA1(sheetR, sheetC);

                        object writeVal = cell.Value;
                        if (cell.IsLocked && writeVal != null && !cell.IsNumeric)
                        {
                            writeVal = "🔒 " + Convert.ToString(writeVal);
                        }
                        valuesMatrix[r, c] = writeVal;

                        if (cell.Meta != null)
                        {
                            cell.Meta.AddressA1 = a1;
                            cell.Meta.SheetRow = sheetR;
                            cell.Meta.SheetCol = sheetC;
                            binding.RenderedCellsByA1[a1] = cell.Meta;
                        }
                    }
                }

                Excel.Range fullTableRange = ws.Range[ToA1(startRow, 1), ToA1(startRow + rows - 1, cols)];
                fullTableRange.Value2 = valuesMatrix;
                fullTableRange.Font.Name = "Microsoft YaHei UI";
                fullTableRange.Font.Size = 10;

                // Header block styling
                Excel.Range hdrRange = ws.Range[ToA1(startRow, 1), ToA1(startRow + computed.HeaderRowCount - 1, cols)];
                hdrRange.Interior.Color = ColorTranslator.ToOle(hdrBg);
                hdrRange.Font.Color = ColorTranslator.ToOle(hdrFg);
                hdrRange.Font.Bold = true;

                // Number Format on data region
                if (rows > computed.HeaderRowCount && cols > computed.RowHeaderColCount && !binding.CurrentLayout.IsDetailMode)
                {
                    Excel.Range dataBlock = ws.Range[
                        ToA1(startRow + computed.HeaderRowCount, computed.RowHeaderColCount + 1),
                        ToA1(startRow + rows - 1, cols)
                    ];
                    dataBlock.NumberFormat = BuildExcelNumberFormat(binding.CurrentLayout);

                    if (binding.PlanningEditMode && binding.WorkStatus != WorkStatusState.Approved)
                    {
                        // Soft input-ready green-ivory background for planning edit mode
                        dataBlock.Interior.Color = ColorTranslator.ToOle(Color.FromArgb(240, 253, 244));
                    }
                }

                // Style Total rows, Total columns, Locked cells, Unsaved edits, and re-attach Semantic Comments!
                for (int r = computed.HeaderRowCount; r < rows; r++)
                {
                    bool rowIsTotal = computed.Grid[r, 0] != null && computed.Grid[r, 0].IsTotal;
                    if (rowIsTotal)
                    {
                        Excel.Range tr = ws.Range[ToA1(startRow + r, 1), ToA1(startRow + r, cols)];
                        tr.Interior.Color = ColorTranslator.ToOle(totalBg);
                        tr.Font.Bold = true;
                    }

                    for (int c = 0; c < cols; c++)
                    {
                        ComputedGridCell gc = computed.Grid[r, c];
                        if (gc == null) continue;
                        string a1 = ToA1(startRow + r, c + 1);

                        if (gc.IsTotal && !rowIsTotal)
                        {
                            Excel.Range tc = ws.Range[a1];
                            tc.Interior.Color = ColorTranslator.ToOle(totalBg);
                            tc.Font.Bold = true;
                        }
                        if (gc.ExceptionAlertLevel > 0 && !gc.IsUnsavedEdit && !gc.IsLocked)
                        {
                            Excel.Range exc = ws.Range[a1];
                            if (gc.ExceptionAlertLevel == 3)
                            {
                                exc.Interior.Color = ColorTranslator.ToOle(Color.FromArgb(254, 226, 226));
                                exc.Font.Color = ColorTranslator.ToOle(Color.FromArgb(185, 28, 28));
                                exc.Font.Bold = true;
                            }
                            else if (gc.ExceptionAlertLevel == 2)
                            {
                                exc.Interior.Color = ColorTranslator.ToOle(Color.FromArgb(254, 249, 195));
                                exc.Font.Color = ColorTranslator.ToOle(Color.FromArgb(161, 98, 7));
                            }
                            else if (gc.ExceptionAlertLevel == 1)
                            {
                                exc.Interior.Color = ColorTranslator.ToOle(Color.FromArgb(220, 252, 231));
                                exc.Font.Color = ColorTranslator.ToOle(Color.FromArgb(21, 128, 61));
                                exc.Font.Bold = true;
                            }
                        }
                        if (gc.IsUnsavedEdit)
                        {
                            Excel.Range ec = ws.Range[a1];
                            ec.Interior.Color = ColorTranslator.ToOle(Color.FromArgb(254, 249, 195)); // Soft yellow unsaved highlight
                            ec.Font.Color = ColorTranslator.ToOle(Color.FromArgb(146, 64, 14));
                            ec.Font.Bold = true;
                        }
                        if (gc.IsLocked)
                        {
                            Excel.Range lc = ws.Range[a1];
                            lc.Interior.Color = ColorTranslator.ToOle(Color.FromArgb(254, 226, 226)); // Locked rose-amber tint
                            lc.Font.Italic = true;
                        }

                        // Re-attach context-aware semantic comment if one exists for this business intersection!
                        if (commentsMap != null && gc.Meta != null && !string.IsNullOrEmpty(gc.Meta.SemanticIntersectionKey))
                        {
                            SemanticCommentEntry cmt;
                            if (commentsMap.TryGetValue(gc.Meta.SemanticIntersectionKey, out cmt))
                            {
                                Excel.Range cc = ws.Range[a1];
                                cc.ClearComments();
                                Excel.Comment added = cc.AddComment(string.Format("[{0} · {1}]\r\n{2}", cmt.Author, cmt.UpdatedAt, cmt.Text));
                                if (added != null && added.Shape != null)
                                {
                                    added.Shape.Width = 190;
                                    added.Shape.Height = 68;
                                }
                            }
                        }
                    }
                }

                // Attach field logic / formula / SQL hover explanations directly to header cells (ONLY when FieldDescriptionsEnabled is ON!)
                if (FieldLogicExplainer.FieldDescriptionsEnabled)
                {
                    int headerCommentLimitCols = Math.Min(cols, 80);
                    for (int r = 0; r < computed.HeaderRowCount; r++)
                    {
                        for (int c = 0; c < headerCommentLimitCols; c++)
                        {
                            ComputedGridCell hgc = computed.Grid[r, c];
                            if (hgc == null || string.IsNullOrEmpty(hgc.HoverTooltipText)) continue;
                            string a1 = ToA1(startRow + r, c + 1);
                            try
                            {
                                Excel.Range hc = ws.Range[a1];
                                hc.ClearComments();
                                Excel.Comment added = hc.AddComment(hgc.HoverTooltipText);
                                if (added != null)
                                {
                                    binding.SystemLogicCommentCells.Add(a1);
                                    added.Visible = false;
                                    if (added.Shape != null)
                                    {
                                        added.Shape.Width = 315;
                                        added.Shape.Height = 165;
                                    }
                                }
                            }
                            catch { }
                        }
                    }
                }

                // Borders & AutoFit
                fullTableRange.Borders.LineStyle = Excel.XlLineStyle.xlContinuous;
                fullTableRange.Borders.Color = ColorTranslator.ToOle(Color.FromArgb(203, 213, 225));
                hdrRange.Borders[Excel.XlBordersIndex.xlEdgeBottom].Weight = Excel.XlBorderWeight.xlMedium;

                Excel.Range autoFitCols = ws.Range[ToA1(startRow, 1), ToA1(startRow + rows - 1, cols)].EntireColumn;
                autoFitCols.AutoFit();
                for (int c = 1; c <= cols; c++)
                {
                    Excel.Range colObj = (Excel.Range)ws.Columns[c];
                    double w = Convert.ToDouble(colObj.ColumnWidth);
                    if (w < 11) colObj.ColumnWidth = 11;
                    else if (w > 34) colObj.ColumnWidth = 34;
                }

                binding.LastStartRow = startRow;
                binding.LastEndRow = startRow + rows - 1;
                binding.LastEndCol = cols;
                binding.LastRefreshedAt = DateTime.Now;
            }
            finally
            {
                app.ScreenUpdating = prevUpdating;
                app.DisplayAlerts = prevAlerts;
            }
        }

        public static Excel.Worksheet CreateDrillThroughDetailSheet(
            Excel.Workbook wb,
            AnalysisDataset ds,
            CellSemanticMeta targetCellMeta
        )
        {
            List<Dictionary<string, object>> matched = new List<Dictionary<string, object>>();
            for (int r = 0; r < ds.Rows.Count; r++)
            {
                Dictionary<string, object> rec = ds.Rows[r];
                bool ok = true;
                foreach (KeyValuePair<string, string> kv in targetCellMeta.DimensionFilterContext)
                {
                    string val = rec.ContainsKey(kv.Key) && rec[kv.Key] != null ? Convert.ToString(rec[kv.Key]) : "";
                    if (!string.Equals(val, kv.Value, StringComparison.OrdinalIgnoreCase))
                    {
                        ok = false; break;
                    }
                }
                if (ok) matched.Add(rec);
            }

            Excel.Worksheet drillWs = (Excel.Worksheet)wb.Worksheets.Add(Type.Missing, wb.Worksheets[wb.Worksheets.Count], Type.Missing, Type.Missing);
            string baseName = "明细下钻_" + DateTime.Now.ToString("HHmmss");
            try { drillWs.Name = baseName; } catch { }

            Excel.Range title = (Excel.Range)drillWs.Cells[1, 1];
            List<string> sliceDesc = new List<string>();
            foreach (KeyValuePair<string, string> kv in targetCellMeta.DimensionFilterContext)
            {
                DataColumnDef cd = ds.FindColumn(kv.Key);
                sliceDesc.Add((cd != null ? cd.DisplayName : kv.Key) + "=" + kv.Value);
            }
            title.Value2 = string.Format("数棱智析 · 底层明细穿透（条件：{0}，共 {1} 条记录）",
                sliceDesc.Count > 0 ? string.Join("，", sliceDesc.ToArray()) : "全量",
                matched.Count);
            title.Font.Bold = true;
            title.Font.Size = 12;
            title.Font.Color = ColorTranslator.ToOle(Color.FromArgb(24, 90, 189));

            int cols = ds.Columns.Count;
            object[,] mat = new object[matched.Count + 1, cols];
            for (int c = 0; c < cols; c++)
            {
                mat[0, c] = ds.Columns[c].DisplayName;
                if (ds.Columns[c].Role == FieldSemanticRole.Identifier && matched.Count > 0)
                {
                    drillWs.Range[ToA1(3, c + 1), ToA1(2 + matched.Count, c + 1)].NumberFormat = "@";
                }
            }
            for (int r = 0; r < matched.Count; r++)
            {
                for (int c = 0; c < cols; c++)
                {
                    string k = ds.Columns[c].Key;
                    mat[r + 1, c] = matched[r].ContainsKey(k) ? matched[r][k] : "";
                }
            }

            Excel.Range tblRange = drillWs.Range[ToA1(2, 1), ToA1(2 + matched.Count, cols)];
            tblRange.Value2 = mat;
            tblRange.Font.Name = "Microsoft YaHei UI";
            tblRange.Font.Size = 10;
            tblRange.Borders.LineStyle = Excel.XlLineStyle.xlContinuous;

            Excel.Range hdr = drillWs.Range[ToA1(2, 1), ToA1(2, cols)];
            hdr.Font.Bold = true;
            hdr.Interior.Color = ColorTranslator.ToOle(Color.FromArgb(219, 234, 254));
            drillWs.Columns.AutoFit();
            ((Excel._Worksheet)drillWs).Activate();
            return drillWs;
        }

        private static string BuildExcelNumberFormat(LayoutSnapshot layout)
        {
            if (layout.DynamicCalc == DynamicCalcKind.PctOfColTotal || layout.NumberFormatKind == "PERCENT")
                return "0.00%";
            if (layout.DynamicCalc == DynamicCalcKind.RankDesc)
                return "0";

            int dec = Math.Max(0, Math.Min(4, layout.DecimalPlaces));
            string zeros = dec > 0 ? "." + new string('0', dec) : "";
            string prefix = layout.NumberFormatKind == "CURRENCY" ? "¥" : "";
            return prefix + "#,##0" + zeros;
        }

        private static void GetThemeColors(ReportThemeStyle theme, out Color titleBg, out Color hdrBg, out Color hdrFg, out Color totalBg)
        {
            if (theme == ReportThemeStyle.EmeraldFinance)
            {
                titleBg = Color.FromArgb(16, 124, 65);
                hdrBg = Color.FromArgb(209, 250, 229);
                hdrFg = Color.FromArgb(6, 78, 59);
                totalBg = Color.FromArgb(236, 253, 245);
                return;
            }
            if (theme == ReportThemeStyle.MinimalAudit)
            {
                titleBg = Color.FromArgb(30, 41, 59);
                hdrBg = Color.FromArgb(226, 232, 240);
                hdrFg = Color.FromArgb(15, 23, 42);
                totalBg = Color.FromArgb(241, 245, 249);
                return;
            }
            titleBg = Color.FromArgb(24, 90, 189);
            hdrBg = Color.FromArgb(219, 234, 254);
            hdrFg = Color.FromArgb(15, 59, 102);
            totalBg = Color.FromArgb(239, 246, 255);
        }

        public static string ExportWorksheetAsStandaloneFile(Excel.Worksheet srcWs, string outputPath)
        {
            if (srcWs == null) throw new ArgumentNullException("srcWs");
            if (string.IsNullOrEmpty(outputPath)) throw new ArgumentException("输出路径不能为空。", "outputPath");

            Excel.Application app = srcWs.Application;
            bool prevAlerts = app.DisplayAlerts;
            bool prevUpdating = app.ScreenUpdating;
            app.DisplayAlerts = false;
            app.ScreenUpdating = false;
            Excel.Workbook tempWb = null;
            try
            {
                string dir = System.IO.Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(dir) && !System.IO.Directory.Exists(dir))
                {
                    System.IO.Directory.CreateDirectory(dir);
                }

                srcWs.Copy(Type.Missing, Type.Missing);
                tempWb = app.ActiveWorkbook;
                Excel.Worksheet copyWs = (Excel.Worksheet)tempWb.ActiveSheet;

                // Freeze live formula cells into pure static values so external recipients have zero #REF!/add-in dependencies
                try
                {
                    Excel.Range used = copyWs.UsedRange;
                    if (used != null)
                    {
                        used.Value2 = used.Value2;
                    }
                }
                catch (Exception freezeEx)
                {
                    throw new InvalidOperationException("冻结导出工作表公式为静态值失败，已中止导出：" + freezeEx.Message, freezeEx);
                }

                string ext = (System.IO.Path.GetExtension(outputPath) ?? ".xlsx").ToLowerInvariant();
                if (ext == ".pdf")
                {
                    try
                    {
                        copyWs.PageSetup.Orientation = Excel.XlPageOrientation.xlLandscape;
                        copyWs.PageSetup.Zoom = false;
                        copyWs.PageSetup.FitToPagesWide = 1;
                        copyWs.PageSetup.FitToPagesTall = false;
                    }
                    catch { }
                    copyWs.ExportAsFixedFormat(
                        Excel.XlFixedFormatType.xlTypePDF,
                        outputPath,
                        Excel.XlFixedFormatQuality.xlQualityStandard,
                        true,
                        false,
                        Type.Missing,
                        Type.Missing,
                        false,
                        Type.Missing
                    );
                }
                else
                {
                    tempWb.SaveAs(
                        outputPath,
                        Excel.XlFileFormat.xlOpenXMLWorkbook,
                        Type.Missing, Type.Missing, false, false,
                        Excel.XlSaveAsAccessMode.xlNoChange,
                        Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing
                    );
                }
                return outputPath;
            }
            finally
            {
                if (tempWb != null)
                {
                    try { tempWb.Close(false, Type.Missing, Type.Missing); } catch { }
                    try { System.Runtime.InteropServices.Marshal.ReleaseComObject(tempWb); } catch { }
                }
                app.DisplayAlerts = prevAlerts;
                app.ScreenUpdating = prevUpdating;
            }
        }
    }
}
