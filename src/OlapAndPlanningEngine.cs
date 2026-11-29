using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using System.Web.Script.Serialization;
using Excel = Microsoft.Office.Interop.Excel;

namespace DataPrism.ExcelAddin
{
    public class ComputedGridCell
    {
        public object Value { get; set; }
        public bool IsTextIdentifier { get; set; }
        public bool IsNumeric { get; set; }
        public bool IsHeader { get; set; }
        public bool IsTotal { get; set; }
        public bool IsLocked { get; set; }
        public bool IsUnsavedEdit { get; set; }
        public int ExceptionAlertLevel { get; set; } // 0=None, 1=Good(Green), 2=Warning(Amber), 3=Bad(Red)
        public CellSemanticMeta Meta { get; set; }
        public string HoverTooltipText { get; set; }
    }

    public class ComputedGridResult
    {
        public string TitleLine { get; set; }
        public string SubtitleLine { get; set; }
        public string ActiveFilterSummary { get; set; }
        public int GridStartRow { get; set; } // 1-based Excel row where table headers start
        public int HeaderRowCount { get; set; }
        public int RowHeaderColCount { get; set; }
        public ComputedGridCell[,] Grid { get; set; }
        public int RowCount { get; set; }
        public int ColCount { get; set; }
        public List<Dictionary<string, object>> FilteredRows { get; set; }
    }

    public static class OlapAndPlanningEngine
    {
        public static string EncodeTuplePart(string part)
        {
            string s = part ?? "(空)";
            return s.Replace("%", "%25").Replace("^", "%5E").Replace("|", "%7C");
        }

        public static string EncodeTupleKey(string[] parts, string emptySentinel)
        {
            if (parts == null || parts.Length == 0) return emptySentinel;
            string[] encoded = new string[parts.Length];
            for (int i = 0; i < parts.Length; i++)
            {
                encoded[i] = EncodeTuplePart(parts[i]);
            }
            return string.Join("^", encoded);
        }

        public static string BuildDefaultIntersectionKey(string datasetId, string rowKey, string colKey, string measureKey)
        {
            string dsPart = (datasetId ?? "").Replace("%", "%25").Replace("|", "%7C");
            string mPart = (measureKey ?? "*").Replace("%", "%25").Replace("|", "%7C");
            return string.Format("{0}|{1}|{2}|{3}", dsPart, rowKey ?? "*", colKey ?? "*", mPart);
        }

        public static LayoutSnapshot BuildSmartInitialLayout(AnalysisDataset ds)
        {
            LayoutSnapshot snap = new LayoutSnapshot();
            List<DataColumnDef> dims = new List<DataColumnDef>();
            List<DataColumnDef> measures = new List<DataColumnDef>();

            for (int i = 0; i < ds.Columns.Count; i++)
            {
                DataColumnDef col = ds.Columns[i];
                if (col.Role == FieldSemanticRole.Dimension) dims.Add(col);
                else if (col.Role == FieldSemanticRole.Measure) measures.Add(col);
            }

            if (dims.Count > 0 && measures.Count > 0)
            {
                snap.IsDetailMode = false;
                DataColumnDef rowDim = dims[0];
                for (int i = 0; i < dims.Count; i++)
                {
                    string nm = dims[i].DisplayName + " " + dims[i].Key;
                    if (nm.IndexOf("大区") >= 0 || nm.IndexOf("区域") >= 0 || nm.IndexOf("部门") >= 0 || nm.IndexOf("region", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        rowDim = dims[i];
                        break;
                    }
                }
                snap.RowDimensions.Add(rowDim.Key);

                for (int i = 0; i < dims.Count; i++)
                {
                    if (dims[i].Key == rowDim.Key) continue;
                    string nm = dims[i].DisplayName + " " + dims[i].Key;
                    if (nm.IndexOf("年月") >= 0 || nm.IndexOf("期间") >= 0 || nm.IndexOf("_ym") >= 0 || nm.IndexOf("产品") >= 0)
                    {
                        snap.ColDimensions.Add(dims[i].Key);
                        break;
                    }
                }

                int mLimit = Math.Min(measures.Count, 2);
                for (int m = 0; m < mLimit; m++)
                {
                    snap.Measures.Add(new SelectedMeasureItem
                    {
                        FieldKey = measures[m].Key,
                        Label = measures[m].DisplayName,
                        Aggregation = measures[m].IsPercent ? AggKind.AVG : AggKind.SUM
                    });
                }
            }
            else
            {
                snap.IsDetailMode = true;
                for (int i = 0; i < Math.Min(ds.Columns.Count, 7); i++)
                {
                    snap.RowDimensions.Add(ds.Columns[i].Key);
                }
            }

            return snap;
        }

        public static List<Dictionary<string, object>> FilterDatasetRows(AnalysisDataset ds, LayoutSnapshot layout)
        {
            List<Dictionary<string, object>> result = new List<Dictionary<string, object>>();
            PromptVariableSet prompts = layout.Prompts ?? new PromptVariableSet();

            for (int r = 0; r < ds.Rows.Count; r++)
            {
                Dictionary<string, object> row = ds.Rows[r];
                bool keep = true;

                // 1. Prompt Variable Filters
                if (!string.IsNullOrEmpty(prompts.RegionFilter) && prompts.RegionFilter != "ALL")
                {
                    bool matchedAnyRegionCol = false;
                    bool hasRegionCol = false;
                    for (int c = 0; c < ds.Columns.Count; c++)
                    {
                        DataColumnDef cd = ds.Columns[c];
                        if (cd.DisplayName.IndexOf("大区") >= 0 || cd.DisplayName.IndexOf("区域") >= 0 || cd.Key.IndexOf("region", StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            hasRegionCol = true;
                            string rv = row.ContainsKey(cd.Key) ? Convert.ToString(row[cd.Key]) : "";
                            if (rv.IndexOf(prompts.RegionFilter, StringComparison.OrdinalIgnoreCase) >= 0)
                            {
                                matchedAnyRegionCol = true;
                                break;
                            }
                        }
                    }
                    if (hasRegionCol && !matchedAnyRegionCol) keep = false;
                }

                if (keep && (!string.IsNullOrEmpty(prompts.PeriodFrom) || !string.IsNullOrEmpty(prompts.PeriodTo)))
                {
                    for (int c = 0; c < ds.Columns.Count; c++)
                    {
                        DataColumnDef cd = ds.Columns[c];
                        if (cd.IsDate && row.ContainsKey(cd.Key))
                        {
                            string dv = Convert.ToString(row[cd.Key]) ?? "";
                            string cmp = dv.Length >= 7 ? dv.Substring(0, 7) : dv;
                            if (!string.IsNullOrEmpty(prompts.PeriodFrom) && string.CompareOrdinal(cmp, prompts.PeriodFrom) < 0)
                            {
                                keep = false; break;
                            }
                            if (!string.IsNullOrEmpty(prompts.PeriodTo) && string.CompareOrdinal(cmp, prompts.PeriodTo) > 0)
                            {
                                keep = false; break;
                            }
                        }
                    }
                }

                if (keep && prompts.MinAmountThreshold > 0)
                {
                    bool anyMeasureCol = false;
                    bool anyMeasureMeets = false;
                    for (int c = 0; c < ds.Columns.Count; c++)
                    {
                        if (ds.Columns[c].Role == FieldSemanticRole.Measure)
                        {
                            anyMeasureCol = true;
                            if (row.ContainsKey(ds.Columns[c].Key))
                            {
                                double mv = ToDouble(row[ds.Columns[c].Key]);
                                if (Math.Abs(mv) >= prompts.MinAmountThreshold)
                                {
                                    anyMeasureMeets = true;
                                    break;
                                }
                            }
                        }
                    }
                    if (anyMeasureCol && !anyMeasureMeets) keep = false;
                }

                if (!keep) continue;

                // 2. Allowed Members Filter
                foreach (KeyValuePair<string, HashSet<string>> kv in layout.AllowedMembersByField)
                {
                    if (kv.Value == null || kv.Value.Count == 0) continue;
                    string val = row.ContainsKey(kv.Key) && row[kv.Key] != null ? Convert.ToString(row[kv.Key]) : "";
                    if (!kv.Value.Contains(val))
                    {
                        keep = false;
                        break;
                    }
                }
                if (!keep) continue;

                // 3. Excluded Members Filter
                foreach (KeyValuePair<string, HashSet<string>> kv in layout.ExcludedMembersByField)
                {
                    if (kv.Value == null || kv.Value.Count == 0) continue;
                    string val = row.ContainsKey(kv.Key) && row[kv.Key] != null ? Convert.ToString(row[kv.Key]) : "";
                    if (kv.Value.Contains(val))
                    {
                        keep = false;
                        break;
                    }
                }

                if (keep) result.Add(row);
            }
            return result;
        }

        public static ComputedGridResult ComputeGrid(AnalysisDataset ds, SheetReportBinding binding)
        {
            LayoutSnapshot layout = binding.CurrentLayout;
            List<Dictionary<string, object>> filtered = FilterDatasetRows(ds, layout);

            string workBadge = binding.WorkStatus == WorkStatusState.Approved
                ? "已审批锁定"
                : (binding.WorkStatus == WorkStatusState.Submitted ? "已提交待审" : "草稿编制中");
            string modeBadge = binding.PlanningEditMode ? "【计划输入就绪】" : "【只读分析模式】";
            string scaleBadge = layout.ScalingDivisor == 10000.0 ? "单位：万元" : (layout.ScalingDivisor == 1000.0 ? "单位：千元" : "单位：元/原值");

            string subtitle = string.Format(
                "数据源：{0}  |  {1}  |  工作状态：{2}  |  {3}  |  记录数：{4}  |  刷新：{5:HH:mm:ss}",
                ds.Name, modeBadge, workBadge, scaleBadge, filtered.Count, DateTime.Now
            );
            string activeFilterBanner = BuildActiveFilterSummary(ds, layout);
            if (layout.ShowActiveFilterBanner && !string.IsNullOrEmpty(activeFilterBanner))
            {
                subtitle = "【当前生效状态】" + activeFilterBanner + "  （点击顶部【回退上一步 / 恢复初始状态】、右键菜单或右侧 × 可随时取消）  ||  " + subtitle;
            }

            ComputedGridResult res = (layout.IsDetailMode || layout.Measures.Count == 0)
                ? ComputeDetailGrid(ds, binding, filtered, subtitle)
                : ComputeCrosstabGrid(ds, binding, filtered, subtitle);
            res.ActiveFilterSummary = activeFilterBanner;
            return res;
        }

        public static string BuildActiveFilterSummary(AnalysisDataset ds, LayoutSnapshot layout)
        {
            if (layout == null) return "";
            List<string> tags = new List<string>();
            if (layout.Prompts != null && !string.IsNullOrEmpty(layout.Prompts.RegionFilter) && layout.Prompts.RegionFilter != "ALL")
            {
                tags.Add("变量大区=" + layout.Prompts.RegionFilter);
            }
            if (layout.Prompts != null && (!string.IsNullOrEmpty(layout.Prompts.PeriodFrom) || !string.IsNullOrEmpty(layout.Prompts.PeriodTo)))
            {
                tags.Add("期间=" + layout.Prompts.PeriodFrom + "~" + layout.Prompts.PeriodTo);
            }
            foreach (KeyValuePair<string, HashSet<string>> kv in layout.AllowedMembersByField)
            {
                if (kv.Value != null && kv.Value.Count > 0)
                {
                    DataColumnDef cd = ds != null ? ds.FindColumn(kv.Key) : null;
                    tags.Add("仅保留:" + (cd != null ? cd.DisplayName : kv.Key) + "=" + string.Join(",", new List<string>(kv.Value).ToArray()));
                }
            }
            foreach (KeyValuePair<string, HashSet<string>> kv in layout.ExcludedMembersByField)
            {
                if (kv.Value != null && kv.Value.Count > 0)
                {
                    DataColumnDef cd = ds != null ? ds.FindColumn(kv.Key) : null;
                    tags.Add("已排除:" + (cd != null ? cd.DisplayName : kv.Key) + "≠" + string.Join(",", new List<string>(kv.Value).ToArray()));
                }
            }
            if (layout.MeasureFilter != null)
            {
                tags.Add(string.Format("数值条件:{0} {1}", layout.MeasureFilter.Operator, layout.MeasureFilter.Value));
            }
            if (layout.SuppressZeros != ZeroSuppressionMode.None)
            {
                tags.Add(layout.SuppressZeros == ZeroSuppressionMode.RowsAndCols ? "零值抑制:行列" : "零值抑制:全零行");
            }
            if (layout.ExceptionRule != null && layout.ExceptionRule.Enabled)
            {
                tags.Add(string.Format("异常红绿灯:红≤{0:N0}/绿≥{1:N0}", layout.ExceptionRule.BadBelowValue, layout.ExceptionRule.GoodAboveValue));
            }
            if (!string.IsNullOrEmpty(layout.SortTargetKey))
            {
                tags.Add("排序:" + (layout.SortAscending ? "升序↑" : "降序↓"));
            }
            if (layout.DynamicCalc != DynamicCalcKind.None)
            {
                tags.Add("本地计算:" + layout.DynamicCalc);
            }
            return string.Join(" | ", tags.ToArray());
        }

        private static ComputedGridResult ComputeDetailGrid(
            AnalysisDataset ds,
            SheetReportBinding binding,
            List<Dictionary<string, object>> rows,
            string subtitle
        )
        {
            LayoutSnapshot layout = binding.CurrentLayout;
            List<DataColumnDef> activeCols = new List<DataColumnDef>();
            List<string> keys = new List<string>();
            keys.AddRange(layout.RowDimensions);
            for (int i = 0; i < layout.ColDimensions.Count; i++)
            {
                if (!keys.Contains(layout.ColDimensions[i])) keys.Add(layout.ColDimensions[i]);
            }
            for (int i = 0; i < layout.Measures.Count; i++)
            {
                if (!layout.Measures[i].IsCustomCalc && !keys.Contains(layout.Measures[i].FieldKey))
                    keys.Add(layout.Measures[i].FieldKey);
            }
            if (keys.Count == 0)
            {
                for (int i = 0; i < ds.Columns.Count; i++) keys.Add(ds.Columns[i].Key);
            }
            for (int i = 0; i < keys.Count; i++)
            {
                DataColumnDef cd = ds.FindColumn(keys[i]);
                if (cd != null) activeCols.Add(cd);
            }

            int totalRows = 1 + rows.Count;
            int totalCols = Math.Max(1, activeCols.Count);
            ComputedGridCell[,] grid = new ComputedGridCell[totalRows, totalCols];

            for (int c = 0; c < activeCols.Count; c++)
            {
                DataColumnDef cd = activeCols[c];
                grid[0, c] = new ComputedGridCell
                {
                    Value = cd.DisplayName,
                    IsHeader = true,
                    Meta = new CellSemanticMeta
                    {
                        CellRole = RenderedCellRole.RowDimHeader,
                        DimensionKey = cd.Key,
                        MeasureKey = cd.Role == FieldSemanticRole.Measure ? cd.Key : null,
                        MeasureLabel = cd.Role == FieldSemanticRole.Measure ? cd.DisplayName : null,
                        IsSystemLogicTooltip = true
                    },
                    HoverTooltipText = FieldLogicExplainer.BuildHoverExplanation(
                        ds,
                        binding,
                        cd,
                        cd.Role == FieldSemanticRole.Measure ? new SelectedMeasureItem { FieldKey = cd.Key, Label = cd.DisplayName, Aggregation = AggKind.SUM } : null,
                        null
                    )
                };
            }

            double factor = (layout.Prompts != null && layout.Prompts.CurrencyFactor > 0 ? layout.Prompts.CurrencyFactor : 1.0)
                            / (layout.ScalingDivisor > 0 ? layout.ScalingDivisor : 1.0);

            for (int r = 0; r < rows.Count; r++)
            {
                Dictionary<string, object> rec = rows[r];
                for (int c = 0; c < activeCols.Count; c++)
                {
                    DataColumnDef cd = activeCols[c];
                    object raw = rec.ContainsKey(cd.Key) ? rec[cd.Key] : null;
                    if (cd.Role == FieldSemanticRole.Measure)
                    {
                        double nv = ToDouble(raw) * factor;
                        grid[r + 1, c] = new ComputedGridCell
                        {
                            Value = nv,
                            IsNumeric = true,
                            Meta = new CellSemanticMeta { CellRole = RenderedCellRole.DataCell, MeasureKey = cd.Key, NumericValue = nv }
                        };
                    }
                    else
                    {
                        string sv = FormatMemberLabel(ds, cd, rec, Convert.ToString(raw), layout.MemberDisplay);
                        grid[r + 1, c] = new ComputedGridCell
                        {
                            Value = sv,
                            IsTextIdentifier = cd.Role == FieldSemanticRole.Identifier,
                            Meta = new CellSemanticMeta { CellRole = RenderedCellRole.RowMember, DimensionKey = cd.Key, MemberRawValue = Convert.ToString(raw) }
                        };
                    }
                }
            }

            return new ComputedGridResult
            {
                TitleLine = ds.Name + "（明细视图）",
                SubtitleLine = subtitle,
                GridStartRow = 3,
                HeaderRowCount = 1,
                RowHeaderColCount = 1,
                Grid = grid,
                RowCount = totalRows,
                ColCount = totalCols,
                FilteredRows = rows
            };
        }

        private class TupleEntry
        {
            public string KeyStr;
            public string[] RawValues;
            public string[] DisplayLabels;
            public List<Dictionary<string, object>> MatchingRows = new List<Dictionary<string, object>>();
        }

        private static ComputedGridResult ComputeCrosstabGrid(
            AnalysisDataset ds,
            SheetReportBinding binding,
            List<Dictionary<string, object>> rows,
            LayoutSnapshot layoutOverride,
            string subtitle
        )
        {
            LayoutSnapshot layout = layoutOverride ?? binding.CurrentLayout;
            List<DataColumnDef> rowDims = new List<DataColumnDef>();
            for (int i = 0; i < layout.RowDimensions.Count; i++)
            {
                DataColumnDef cd = ds.FindColumn(layout.RowDimensions[i]);
                if (cd != null) rowDims.Add(cd);
            }
            List<DataColumnDef> colDims = new List<DataColumnDef>();
            for (int i = 0; i < layout.ColDimensions.Count; i++)
            {
                DataColumnDef cd = ds.FindColumn(layout.ColDimensions[i]);
                if (cd != null) colDims.Add(cd);
            }

            Dictionary<string, TupleEntry> rowTupleMap = new Dictionary<string, TupleEntry>(StringComparer.OrdinalIgnoreCase);
            List<TupleEntry> rowTuples = new List<TupleEntry>();

            Dictionary<string, TupleEntry> colTupleMap = new Dictionary<string, TupleEntry>(StringComparer.OrdinalIgnoreCase);
            List<TupleEntry> colTuples = new List<TupleEntry>();

            Dictionary<string, List<Dictionary<string, object>>> bucketMap = new Dictionary<string, List<Dictionary<string, object>>>(StringComparer.OrdinalIgnoreCase);

            for (int i = 0; i < rows.Count; i++)
            {
                Dictionary<string, object> rec = rows[i];

                string[] rRaw = new string[rowDims.Count];
                string[] rDisp = new string[rowDims.Count];
                for (int d = 0; d < rowDims.Count; d++)
                {
                    string rv = rec.ContainsKey(rowDims[d].Key) && rec[rowDims[d].Key] != null ? Convert.ToString(rec[rowDims[d].Key]) : "(空)";
                    rRaw[d] = rv;
                    rDisp[d] = FormatMemberLabel(ds, rowDims[d], rec, rv, layout.MemberDisplay);
                }
                string rKey = EncodeTupleKey(rRaw, "__ALL_ROWS__");
                TupleEntry rte;
                if (!rowTupleMap.TryGetValue(rKey, out rte))
                {
                    rte = new TupleEntry { KeyStr = rKey, RawValues = rRaw, DisplayLabels = rDisp };
                    rowTupleMap[rKey] = rte;
                    rowTuples.Add(rte);
                }
                rte.MatchingRows.Add(rec);

                string[] cRaw = new string[colDims.Count];
                string[] cDisp = new string[colDims.Count];
                for (int d = 0; d < colDims.Count; d++)
                {
                    string cv = rec.ContainsKey(colDims[d].Key) && rec[colDims[d].Key] != null ? Convert.ToString(rec[colDims[d].Key]) : "(空)";
                    cRaw[d] = cv;
                    cDisp[d] = FormatMemberLabel(ds, colDims[d], rec, cv, layout.MemberDisplay);
                }
                string cKey = EncodeTupleKey(cRaw, "__ALL_COLS__");
                TupleEntry cte;
                if (!colTupleMap.TryGetValue(cKey, out cte))
                {
                    cte = new TupleEntry { KeyStr = cKey, RawValues = cRaw, DisplayLabels = cDisp };
                    colTupleMap[cKey] = cte;
                    colTuples.Add(cte);
                }
                cte.MatchingRows.Add(rec);

                string bKey = rKey + "||" + cKey;
                List<Dictionary<string, object>> bucket;
                if (!bucketMap.TryGetValue(bKey, out bucket))
                {
                    bucket = new List<Dictionary<string, object>>();
                    bucketMap[bKey] = bucket;
                }
                bucket.Add(rec);
            }

            if (rowTuples.Count == 0)
            {
                rowTuples.Add(new TupleEntry { KeyStr = "__EMPTY__", RawValues = new string[rowDims.Count], DisplayLabels = new string[rowDims.Count] });
            }
            if (colTuples.Count == 0)
            {
                colTuples.Add(new TupleEntry { KeyStr = "__ALL_COLS__", RawValues = new string[colDims.Count], DisplayLabels = new string[colDims.Count] });
            }

            colTuples.Sort(delegate(TupleEntry a, TupleEntry b) { return string.Compare(a.KeyStr, b.KeyStr, StringComparison.OrdinalIgnoreCase); });

            List<SelectedMeasureItem> measures = layout.Measures;
            bool showRowTotals = layout.ShowRowTotalCol && colDims.Count > 0;
            bool showGrandTotal = layout.ShowGrandTotalRow && rowDims.Count > 0;

            double currencyFactor = layout.Prompts != null && layout.Prompts.CurrencyFactor > 0 ? layout.Prompts.CurrencyFactor : 1.0;
            double scaleDiv = layout.ScalingDivisor > 0 ? layout.ScalingDivisor : 1.0;

            // Evaluate raw matrix [rowIdx, colTupleIdx, measureIdx] including planning deltas
            int rCount = rowTuples.Count;
            int ctCount = colTuples.Count;
            int mCount = measures.Count;
            double[,,] cellValues = new double[rCount, ctCount, mCount];
            double[,] rowTotals = new double[rCount, mCount];

            for (int r = 0; r < rCount; r++)
            {
                for (int m = 0; m < mCount; m++)
                {
                    SelectedMeasureItem mi = measures[m];
                    bool isRatio = IsRatioCustomCalc(mi);
                    List<BucketSliceItem> rowBuckets = new List<BucketSliceItem>(ctCount);
                    for (int ct = 0; ct < ctCount; ct++)
                    {
                        string bKey = rowTuples[r].KeyStr + "||" + colTuples[ct].KeyStr;
                        List<Dictionary<string, object>> bRows;
                        bucketMap.TryGetValue(bKey, out bRows);
                        rowBuckets.Add(new BucketSliceItem { RowKey = rowTuples[r].KeyStr, ColKey = colTuples[ct].KeyStr, Rows = bRows });

                        double rawVal = EvaluateMeasureWithPlanning(ds, binding, mi, bRows, rowTuples[r].KeyStr, colTuples[ct].KeyStr);
                        cellValues[r, ct, m] = isRatio ? rawVal : ((rawVal * currencyFactor) / scaleDiv);
                    }

                    double rtRaw = EvaluateSliceMeasureWithPlanning(ds, binding, mi, rowBuckets);
                    rowTotals[r, m] = isRatio ? rtRaw : ((rtRaw * currencyFactor) / scaleDiv);
                }
            }

            // Apply Measure Filter (TopN / BottomN / >= / <=) on primary measure row total
            List<int> keptRowIndices = new List<int>();
            for (int r = 0; r < rCount; r++) keptRowIndices.Add(r);

            if (layout.MeasureFilter != null && mCount > 0)
            {
                int targetM = 0;
                for (int m = 0; m < mCount; m++)
                {
                    if (string.Equals(measures[m].FieldKey, layout.MeasureFilter.MeasureKey, StringComparison.OrdinalIgnoreCase))
                    {
                        targetM = m; break;
                    }
                }

                MeasureFilterRule mf = layout.MeasureFilter;
                if (mf.Operator == MeasureFilterOp.GreaterOrEqual)
                {
                    keptRowIndices.RemoveAll(delegate(int ri) { return rowTotals[ri, targetM] < mf.Value; });
                }
                else if (mf.Operator == MeasureFilterOp.LessOrEqual)
                {
                    keptRowIndices.RemoveAll(delegate(int ri) { return rowTotals[ri, targetM] > mf.Value; });
                }
                else if (mf.Operator == MeasureFilterOp.TopN || mf.Operator == MeasureFilterOp.BottomN)
                {
                    keptRowIndices.Sort(delegate(int a, int b)
                    {
                        return mf.Operator == MeasureFilterOp.TopN
                            ? rowTotals[b, targetM].CompareTo(rowTotals[a, targetM])
                            : rowTotals[a, targetM].CompareTo(rowTotals[b, targetM]);
                    });
                    int take = Math.Max(1, (int)Math.Round(mf.Value));
                    if (keptRowIndices.Count > take)
                    {
                        keptRowIndices.RemoveRange(take, keptRowIndices.Count - take);
                    }
                }
            }

            // Apply Zero Suppression on Rows & Columns
            if (layout.SuppressZeros != ZeroSuppressionMode.None && mCount > 0)
            {
                List<int> nonZeroRows = new List<int>();
                for (int ki = 0; ki < keptRowIndices.Count; ki++)
                {
                    int rIdx = keptRowIndices[ki];
                    bool anyNonZero = false;
                    for (int ct = 0; ct < ctCount && !anyNonZero; ct++)
                    {
                        for (int m = 0; m < mCount; m++)
                        {
                            if (Math.Abs(cellValues[rIdx, ct, m]) > 1e-9) { anyNonZero = true; break; }
                        }
                    }
                    if (anyNonZero) nonZeroRows.Add(rIdx);
                }
                if (nonZeroRows.Count > 0)
                {
                    keptRowIndices = nonZeroRows;
                }

                if (layout.SuppressZeros == ZeroSuppressionMode.RowsAndCols && ctCount > 1)
                {
                    List<TupleEntry> nonZeroCols = new List<TupleEntry>();
                    List<int> keptColOldIndices = new List<int>();
                    for (int ct = 0; ct < ctCount; ct++)
                    {
                        bool anyColNonZero = false;
                        for (int ki = 0; ki < keptRowIndices.Count && !anyColNonZero; ki++)
                        {
                            for (int m = 0; m < mCount; m++)
                            {
                                if (Math.Abs(cellValues[keptRowIndices[ki], ct, m]) > 1e-9) { anyColNonZero = true; break; }
                            }
                        }
                        if (anyColNonZero)
                        {
                            nonZeroCols.Add(colTuples[ct]);
                            keptColOldIndices.Add(ct);
                        }
                    }
                    if (nonZeroCols.Count > 0 && nonZeroCols.Count < ctCount)
                    {
                        double[,,] compactedCells = new double[rCount, nonZeroCols.Count, mCount];
                        for (int r = 0; r < rCount; r++)
                        {
                            for (int nct = 0; nct < keptColOldIndices.Count; nct++)
                            {
                                for (int m = 0; m < mCount; m++)
                                {
                                    compactedCells[r, nct, m] = cellValues[r, keptColOldIndices[nct], m];
                                }
                            }
                        }
                        colTuples = nonZeroCols;
                        ctCount = nonZeroCols.Count;
                        cellValues = compactedCells;

                        // Recompute rowTotals across kept non-zero columns for non-SUM aggregations
                        for (int ki = 0; ki < keptRowIndices.Count; ki++)
                        {
                            int rIdx = keptRowIndices[ki];
                            for (int m = 0; m < mCount; m++)
                            {
                                SelectedMeasureItem mi = measures[m];
                                bool isRatio = IsRatioCustomCalc(mi);
                                List<BucketSliceItem> rowBuckets = new List<BucketSliceItem>(ctCount);
                                for (int ct = 0; ct < ctCount; ct++)
                                {
                                    string bKey = rowTuples[rIdx].KeyStr + "||" + colTuples[ct].KeyStr;
                                    List<Dictionary<string, object>> bRows;
                                    bucketMap.TryGetValue(bKey, out bRows);
                                    rowBuckets.Add(new BucketSliceItem { RowKey = rowTuples[rIdx].KeyStr, ColKey = colTuples[ct].KeyStr, Rows = bRows });
                                }
                                double rtRaw = EvaluateSliceMeasureWithPlanning(ds, binding, mi, rowBuckets);
                                rowTotals[rIdx, m] = isRatio ? rtRaw : ((rtRaw * currencyFactor) / scaleDiv);
                            }
                        }
                    }
                }
            }

            // Apply Sorting (supports both Row Total AND clicked specific Period/Column Slice!)
            if (!string.IsNullOrEmpty(layout.SortTargetKey))
            {
                int sortMIdx = -1;
                for (int m = 0; m < mCount; m++)
                {
                    if (string.Equals(measures[m].FieldKey, layout.SortTargetKey, StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(measures[m].Label, layout.SortTargetKey, StringComparison.OrdinalIgnoreCase))
                    {
                        sortMIdx = m;
                        break;
                    }
                }
                int sortCtIdx = -1;
                if (!string.IsNullOrEmpty(layout.SortColTupleKey))
                {
                    for (int ct = 0; ct < ctCount; ct++)
                    {
                        if (string.Equals(colTuples[ct].KeyStr, layout.SortColTupleKey, StringComparison.OrdinalIgnoreCase))
                        {
                            sortCtIdx = ct;
                            break;
                        }
                    }
                }
                bool asc = layout.SortAscending;
                keptRowIndices.Sort(delegate(int a, int b)
                {
                    if (sortMIdx >= 0)
                    {
                        double va = sortCtIdx >= 0 ? cellValues[a, sortCtIdx, sortMIdx] : rowTotals[a, sortMIdx];
                        double vb = sortCtIdx >= 0 ? cellValues[b, sortCtIdx, sortMIdx] : rowTotals[b, sortMIdx];
                        int cmp = va.CompareTo(vb);
                        if (cmp != 0) return asc ? cmp : -cmp;
                    }
                    int sc = string.Compare(rowTuples[a].KeyStr, rowTuples[b].KeyStr, StringComparison.OrdinalIgnoreCase);
                    return asc ? sc : -sc;
                });
            }
            else
            {
                keptRowIndices.Sort(delegate(int a, int b)
                {
                    return string.Compare(rowTuples[a].KeyStr, rowTuples[b].KeyStr, StringComparison.OrdinalIgnoreCase);
                });
            }

            // Compute Column Totals & Grand Corner accurately across kept rows & columns (Weighted AVG / Distinct Union / Min / Max / CustomCalc)
            double[,] colTotals = new double[ctCount, mCount];
            double[] grandCorner = new double[mCount];
            for (int m = 0; m < mCount; m++)
            {
                SelectedMeasureItem mi = measures[m];
                bool isRatio = IsRatioCustomCalc(mi);
                List<BucketSliceItem> grandBuckets = new List<BucketSliceItem>(keptRowIndices.Count * ctCount);
                for (int ct = 0; ct < ctCount; ct++)
                {
                    List<BucketSliceItem> colBuckets = new List<BucketSliceItem>(keptRowIndices.Count);
                    for (int ki = 0; ki < keptRowIndices.Count; ki++)
                    {
                        int rIdx = keptRowIndices[ki];
                        string bKey = rowTuples[rIdx].KeyStr + "||" + colTuples[ct].KeyStr;
                        List<Dictionary<string, object>> bRows;
                        bucketMap.TryGetValue(bKey, out bRows);
                        BucketSliceItem bsItem = new BucketSliceItem { RowKey = rowTuples[rIdx].KeyStr, ColKey = colTuples[ct].KeyStr, Rows = bRows };
                        colBuckets.Add(bsItem);
                        grandBuckets.Add(bsItem);
                    }
                    double ctRaw = EvaluateSliceMeasureWithPlanning(ds, binding, mi, colBuckets);
                    colTotals[ct, m] = isRatio ? ctRaw : ((ctRaw * currencyFactor) / scaleDiv);
                }
                double grRaw = EvaluateSliceMeasureWithPlanning(ds, binding, mi, grandBuckets);
                grandCorner[m] = isRatio ? grRaw : ((grRaw * currencyFactor) / scaleDiv);
            }

            // Apply Dynamic Calculation transformation (% Share / Rank / RunningSum) if enabled
            double[,,] displayValues = new double[rCount, ctCount, mCount];
            for (int ki = 0; ki < keptRowIndices.Count; ki++)
            {
                int r = keptRowIndices[ki];
                for (int ct = 0; ct < ctCount; ct++)
                {
                    for (int m = 0; m < mCount; m++)
                    {
                        displayValues[r, ct, m] = cellValues[r, ct, m];
                    }
                }
            }

            if (layout.DynamicCalc != DynamicCalcKind.None)
            {
                for (int ct = 0; ct < ctCount; ct++)
                {
                    for (int m = 0; m < mCount; m++)
                    {
                        if (layout.DynamicCalc == DynamicCalcKind.PctOfColTotal)
                        {
                            double denom = colTotals[ct, m];
                            for (int ki = 0; ki < keptRowIndices.Count; ki++)
                            {
                                int r = keptRowIndices[ki];
                                displayValues[r, ct, m] = Math.Abs(denom) > 1e-9 ? cellValues[r, ct, m] / denom : 0.0;
                            }
                        }
                        else if (layout.DynamicCalc == DynamicCalcKind.RunningSum)
                        {
                            double run = 0;
                            for (int ki = 0; ki < keptRowIndices.Count; ki++)
                            {
                                int r = keptRowIndices[ki];
                                run += cellValues[r, ct, m];
                                displayValues[r, ct, m] = run;
                            }
                        }
                        else if (layout.DynamicCalc == DynamicCalcKind.RankDesc)
                        {
                            for (int ki = 0; ki < keptRowIndices.Count; ki++)
                            {
                                int r = keptRowIndices[ki];
                                double myVal = cellValues[r, ct, m];
                                int rank = 1;
                                for (int kj = 0; kj < keptRowIndices.Count; kj++)
                                {
                                    if (cellValues[keptRowIndices[kj], ct, m] > myVal + 1e-9) rank++;
                                }
                                displayValues[r, ct, m] = rank;
                            }
                        }
                        else if (layout.DynamicCalc == DynamicCalcKind.NormalizeFirstRow100)
                        {
                            double firstBase = keptRowIndices.Count > 0 ? cellValues[keptRowIndices[0], ct, m] : 0.0;
                            for (int ki = 0; ki < keptRowIndices.Count; ki++)
                            {
                                int r = keptRowIndices[ki];
                                displayValues[r, ct, m] = Math.Abs(firstBase) > 1e-9 ? (cellValues[r, ct, m] / firstBase) * 100.0 : 0.0;
                            }
                        }
                    }
                }
            }

            // Assemble final 2D ComputedGridCell matrix
            bool compactRows = layout.CompactHierarchyInRows && rowDims.Count > 1;
            int rowHdrCols = rowDims.Count == 0 ? 1 : (compactRows ? 1 : rowDims.Count);
            int headerRows = colDims.Count + 1;
            int dataGroupCols = ctCount * mCount + (showRowTotals ? mCount : 0);
            int totalOutCols = rowHdrCols + dataGroupCols;
            int bodyOutRows = keptRowIndices.Count + (showGrandTotal ? 1 : 0);
            int totalOutRows = headerRows + bodyOutRows;

            ComputedGridCell[,] grid = new ComputedGridCell[totalOutRows, totalOutCols];

            // Top-left dimension header cells
            for (int hr = 0; hr < headerRows; hr++)
            {
                for (int rc = 0; rc < rowHdrCols; rc++)
                {
                    string lbl = "";
                    string dKey = "";
                    if (hr == headerRows - 1)
                    {
                        if (rowDims.Count == 0) lbl = "汇总维度";
                        else if (compactRows)
                        {
                            List<string> names = new List<string>();
                            for (int i = 0; i < rowDims.Count; i++) names.Add(rowDims[i].DisplayName);
                            lbl = string.Join(" / ", names.ToArray());
                            dKey = rowDims[0].Key;
                        }
                        else
                        {
                            lbl = rowDims[rc].DisplayName;
                            dKey = rowDims[rc].Key;
                        }
                    }
                    else if (rc == rowHdrCols - 1 && hr < colDims.Count)
                    {
                        lbl = colDims[hr].DisplayName + " ▸";
                        dKey = colDims[hr].Key;
                    }

                    string hRoleStr = (hr == headerRows - 1 && !string.IsNullOrEmpty(dKey))
                        ? FieldLogicExplainer.BuildHoverExplanation(ds, binding, ds.FindColumn(dKey), null, null)
                        : (!string.IsNullOrEmpty(dKey) ? FieldLogicExplainer.BuildHoverExplanation(ds, binding, ds.FindColumn(dKey), null, null) : null);

                    grid[hr, rc] = new ComputedGridCell
                    {
                        Value = lbl,
                        IsHeader = true,
                        Meta = new CellSemanticMeta
                        {
                            CellRole = RenderedCellRole.RowDimHeader,
                            DimensionKey = dKey,
                            IsSystemLogicTooltip = true
                        },
                        HoverTooltipText = hRoleStr
                    };
                }
            }

            // Column headers
            int colCursor = rowHdrCols;
            for (int ct = 0; ct < ctCount; ct++)
            {
                for (int m = 0; m < mCount; m++)
                {
                    for (int cdIdx = 0; cdIdx < colDims.Count; cdIdx++)
                    {
                        string cLbl = colTuples[ct].DisplayLabels != null && cdIdx < colTuples[ct].DisplayLabels.Length
                            ? colTuples[ct].DisplayLabels[cdIdx]
                            : "";
                        CellSemanticMeta cmMeta = new CellSemanticMeta
                        {
                            CellRole = RenderedCellRole.ColMember,
                            DimensionKey = colDims[cdIdx].Key,
                            MemberRawValue = colTuples[ct].RawValues[cdIdx],
                            ColTupleKey = colTuples[ct].KeyStr,
                            IsSystemLogicTooltip = true
                        };
                        for (int k = 0; k <= cdIdx; k++)
                        {
                            cmMeta.DimensionFilterContext[colDims[k].Key] = colTuples[ct].RawValues[k];
                        }
                        grid[cdIdx, colCursor] = new ComputedGridCell
                        {
                            Value = cLbl,
                            IsHeader = true,
                            Meta = cmMeta,
                            HoverTooltipText = FieldLogicExplainer.BuildHoverExplanation(ds, binding, colDims[cdIdx], null, cmMeta)
                        };
                    }
                    CellSemanticMeta mhMeta = new CellSemanticMeta
                    {
                        CellRole = RenderedCellRole.MeasureHeader,
                        MeasureKey = measures[m].FieldKey,
                        MeasureLabel = measures[m].Label,
                        ColTupleKey = colTuples[ct].KeyStr,
                        IsSystemLogicTooltip = true
                    };
                    for (int cdIdx = 0; cdIdx < colDims.Count; cdIdx++)
                    {
                        mhMeta.DimensionFilterContext[colDims[cdIdx].Key] = colTuples[ct].RawValues[cdIdx];
                    }
                    grid[headerRows - 1, colCursor] = new ComputedGridCell
                    {
                        Value = FormatMeasureHeaderTitle(measures[m].Label, layout.DynamicCalc),
                        IsHeader = true,
                        Meta = mhMeta,
                        HoverTooltipText = FieldLogicExplainer.BuildHoverExplanation(
                            ds, binding, ds.FindColumn(measures[m].FieldKey), measures[m], mhMeta
                        )
                    };
                    colCursor++;
                }
            }

            if (showRowTotals)
            {
                for (int m = 0; m < mCount; m++)
                {
                    for (int cdIdx = 0; cdIdx < colDims.Count; cdIdx++)
                    {
                        grid[cdIdx, colCursor] = new ComputedGridCell
                        {
                            Value = cdIdx == 0 ? "行汇总" : "",
                            IsHeader = true,
                            IsTotal = true,
                            Meta = new CellSemanticMeta { CellRole = RenderedCellRole.ColDimHeader, IsSystemLogicTooltip = true }
                        };
                    }
                    CellSemanticMeta rtHdrMeta = new CellSemanticMeta
                    {
                        CellRole = RenderedCellRole.MeasureHeader,
                        MeasureKey = measures[m].FieldKey,
                        MeasureLabel = measures[m].Label,
                        ColTupleKey = "__ROW_TOTAL__",
                        IsSystemLogicTooltip = true
                    };
                    grid[headerRows - 1, colCursor] = new ComputedGridCell
                    {
                        Value = measures[m].Label,
                        IsHeader = true,
                        IsTotal = true,
                        Meta = rtHdrMeta,
                        HoverTooltipText = FieldLogicExplainer.BuildHoverExplanation(
                            ds, binding, ds.FindColumn(measures[m].FieldKey), measures[m], rtHdrMeta
                        )
                    };
                    colCursor++;
                }
            }

            // Helper action to write Grand Total row at outRow
            int nextBodyRow = headerRows;
            if (showGrandTotal && layout.TotalsAtTop)
            {
                WriteGrandTotalRow(ds, binding, grid, nextBodyRow++, rowHdrCols, ctCount, mCount, showRowTotals, colTuples, measures, colTotals, grandCorner, layout);
            }

            // Data rows
            for (int ki = 0; ki < keptRowIndices.Count; ki++)
            {
                int r = keptRowIndices[ki];
                TupleEntry rt = rowTuples[r];
                int outR = nextBodyRow++;

                if (rowDims.Count == 0)
                {
                    grid[outR, 0] = new ComputedGridCell
                    {
                        Value = "全部汇总",
                        Meta = new CellSemanticMeta { CellRole = RenderedCellRole.RowMember, RowTupleKey = rt.KeyStr }
                    };
                }
                else if (compactRows)
                {
                    StringBuilder sb = new StringBuilder();
                    for (int d = 0; d < rt.DisplayLabels.Length; d++)
                    {
                        if (d > 0) sb.Append(" ▸ ");
                        sb.Append(rt.DisplayLabels[d]);
                    }
                    grid[outR, 0] = new ComputedGridCell
                    {
                        Value = sb.ToString(),
                        Meta = BuildRowMemberMeta(rowDims, rt, rowDims.Count - 1)
                    };
                }
                else
                {
                    for (int d = 0; d < rowDims.Count; d++)
                    {
                        grid[outR, d] = new ComputedGridCell
                        {
                            Value = rt.DisplayLabels[d],
                            IsTextIdentifier = rowDims[d].Role == FieldSemanticRole.Identifier,
                            Meta = BuildRowMemberMeta(rowDims, rt, d)
                        };
                    }
                }

                int dc = rowHdrCols;
                for (int ct = 0; ct < ctCount; ct++)
                {
                    TupleEntry cte = colTuples[ct];
                    for (int m = 0; m < mCount; m++)
                    {
                        SelectedMeasureItem mi = measures[m];
                        string semKey = BuildDefaultIntersectionKey(ds.DatasetId, rt.KeyStr, cte.KeyStr, mi.FieldKey);
                        bool isLocked = binding.LockedSemanticKeys.Contains(semKey);
                        bool isDirty = binding.UnsavedPlanningDeltaBySemanticKey.ContainsKey(semKey);
                        double numVal = displayValues[r, ct, m];

                        CellSemanticMeta meta = new CellSemanticMeta
                        {
                            CellRole = RenderedCellRole.DataCell,
                            RowTupleKey = rt.KeyStr,
                            ColTupleKey = cte.KeyStr,
                            MeasureKey = mi.FieldKey,
                            MeasureLabel = mi.Label,
                            NumericValue = numVal,
                            SemanticIntersectionKey = semKey
                        };
                        for (int d = 0; d < rowDims.Count; d++) meta.DimensionFilterContext[rowDims[d].Key] = rt.RawValues[d];
                        for (int d = 0; d < colDims.Count; d++) meta.DimensionFilterContext[colDims[d].Key] = cte.RawValues[d];

                        grid[outR, dc++] = new ComputedGridCell
                        {
                            Value = numVal,
                            IsNumeric = true,
                            IsLocked = isLocked,
                            IsUnsavedEdit = isDirty,
                            ExceptionAlertLevel = EvaluateExceptionLevel(layout.ExceptionRule, mi.FieldKey, numVal),
                            Meta = meta
                        };
                    }
                }

                if (showRowTotals)
                {
                    for (int m = 0; m < mCount; m++)
                    {
                        SelectedMeasureItem mi = measures[m];
                        double rtNum = layout.DynamicCalc == DynamicCalcKind.PctOfColTotal
                            ? (Math.Abs(grandCorner[m]) > 1e-9 ? rowTotals[r, m] / grandCorner[m] : 0.0)
                            : rowTotals[r, m];
                        string semKey = BuildDefaultIntersectionKey(ds.DatasetId, rt.KeyStr, "__ROW_TOTAL__", mi.FieldKey);

                        CellSemanticMeta meta = new CellSemanticMeta
                        {
                            CellRole = RenderedCellRole.RowTotalCell,
                            RowTupleKey = rt.KeyStr,
                            ColTupleKey = "__ROW_TOTAL__",
                            MeasureKey = mi.FieldKey,
                            MeasureLabel = mi.Label,
                            NumericValue = rtNum,
                            SemanticIntersectionKey = semKey
                        };
                        for (int d = 0; d < rowDims.Count; d++) meta.DimensionFilterContext[rowDims[d].Key] = rt.RawValues[d];

                        grid[outR, dc++] = new ComputedGridCell
                        {
                            Value = rtNum,
                            IsNumeric = true,
                            IsTotal = true,
                            Meta = meta
                        };
                    }
                }
            }

            if (showGrandTotal && !layout.TotalsAtTop)
            {
                WriteGrandTotalRow(ds, binding, grid, nextBodyRow++, rowHdrCols, ctCount, mCount, showRowTotals, colTuples, measures, colTotals, grandCorner, layout);
            }

            return new ComputedGridResult
            {
                TitleLine = ds.Name,
                SubtitleLine = subtitle,
                GridStartRow = 3,
                HeaderRowCount = headerRows,
                RowHeaderColCount = rowHdrCols,
                Grid = grid,
                RowCount = totalOutRows,
                ColCount = totalOutCols,
                FilteredRows = rows
            };
        }

        private static ComputedGridResult ComputeCrosstabGrid(
            AnalysisDataset ds,
            SheetReportBinding binding,
            List<Dictionary<string, object>> rows,
            string subtitle
        )
        {
            return ComputeCrosstabGrid(ds, binding, rows, null, subtitle);
        }

        private static CellSemanticMeta BuildRowMemberMeta(List<DataColumnDef> rowDims, TupleEntry rt, int dimIndex)
        {
            CellSemanticMeta m = new CellSemanticMeta
            {
                CellRole = RenderedCellRole.RowMember,
                DimensionKey = rowDims[dimIndex].Key,
                MemberRawValue = rt.RawValues[dimIndex],
                RowTupleKey = rt.KeyStr
            };
            for (int d = 0; d <= dimIndex && d < rowDims.Count; d++)
            {
                m.DimensionFilterContext[rowDims[d].Key] = rt.RawValues[d];
            }
            return m;
        }

        private static void WriteGrandTotalRow(
            AnalysisDataset ds,
            SheetReportBinding binding,
            ComputedGridCell[,] grid,
            int outR,
            int rowHdrCols,
            int ctCount,
            int mCount,
            bool showRowTotals,
            List<TupleEntry> colTuples,
            List<SelectedMeasureItem> measures,
            double[,] colTotals,
            double[] grandCorner,
            LayoutSnapshot layout
        )
        {
            for (int rc = 0; rc < rowHdrCols; rc++)
            {
                grid[outR, rc] = new ComputedGridCell
                {
                    Value = rc == 0 ? "总计" : "",
                    IsTotal = true,
                    Meta = new CellSemanticMeta { CellRole = RenderedCellRole.GrandTotalCell }
                };
            }
            int dc = rowHdrCols;
            for (int ct = 0; ct < ctCount; ct++)
            {
                string cTupleKey = (colTuples != null && ct < colTuples.Count) ? colTuples[ct].KeyStr : ("ct_" + ct);
                for (int m = 0; m < mCount; m++)
                {
                    double val = layout.DynamicCalc == DynamicCalcKind.PctOfColTotal ? 1.0 : colTotals[ct, m];
                    grid[outR, dc++] = new ComputedGridCell
                    {
                        Value = val,
                        IsNumeric = true,
                        IsTotal = true,
                        Meta = new CellSemanticMeta
                        {
                            CellRole = RenderedCellRole.ColTotalCell,
                            ColTupleKey = cTupleKey,
                            MeasureKey = measures[m].FieldKey,
                            MeasureLabel = measures[m].Label,
                            NumericValue = val,
                            SemanticIntersectionKey = BuildDefaultIntersectionKey(ds.DatasetId, "__COL_TOTAL__", cTupleKey, measures[m].FieldKey)
                        }
                    };
                }
            }
            if (showRowTotals)
            {
                for (int m = 0; m < mCount; m++)
                {
                    double val = layout.DynamicCalc == DynamicCalcKind.PctOfColTotal ? 1.0 : grandCorner[m];
                    grid[outR, dc++] = new ComputedGridCell
                    {
                        Value = val,
                        IsNumeric = true,
                        IsTotal = true,
                        Meta = new CellSemanticMeta
                        {
                            CellRole = RenderedCellRole.GrandTotalCell,
                            MeasureKey = measures[m].FieldKey,
                            MeasureLabel = measures[m].Label,
                            NumericValue = val,
                            SemanticIntersectionKey = BuildDefaultIntersectionKey(ds.DatasetId, "__GRAND_TOTAL__", "__GRAND_TOTAL__", measures[m].FieldKey)
                        }
                    };
                }
            }
        }

        private class BucketSliceItem
        {
            public string RowKey;
            public string ColKey;
            public List<Dictionary<string, object>> Rows;
        }

        private static bool IsRatioCustomCalc(SelectedMeasureItem mi)
        {
            return mi != null && mi.IsCustomCalc && mi.CustomCalc != null &&
                   (mi.CustomCalc.Operator == CalcOperator.Divide || mi.CustomCalc.Operator == CalcOperator.PctVariance);
        }

        private static double EvaluateSliceMeasureWithPlanning(
            AnalysisDataset ds,
            SheetReportBinding binding,
            SelectedMeasureItem mi,
            List<BucketSliceItem> buckets
        )
        {
            if (mi == null) return 0.0;
            if (mi.IsCustomCalc && mi.CustomCalc != null)
            {
                CustomCalculatedMeasure cc = mi.CustomCalc;
                SelectedMeasureItem leftItem = new SelectedMeasureItem { FieldKey = cc.LeftMeasureKey, Aggregation = cc.LeftAgg };
                double leftVal = EvaluateSliceMeasureWithPlanning(ds, binding, leftItem, buckets);
                double rightVal = cc.UseConstantRight
                    ? cc.ConstantRight
                    : EvaluateSliceMeasureWithPlanning(ds, binding, new SelectedMeasureItem { FieldKey = cc.RightMeasureKey, Aggregation = cc.RightAgg }, buckets);

                switch (cc.Operator)
                {
                    case CalcOperator.Add: return leftVal + rightVal;
                    case CalcOperator.Subtract: return leftVal - rightVal;
                    case CalcOperator.Multiply: return leftVal * rightVal;
                    case CalcOperator.Divide: return Math.Abs(rightVal) > 1e-9 ? leftVal / rightVal : 0.0;
                    case CalcOperator.PctVariance: return Math.Abs(rightVal) > 1e-9 ? (leftVal - rightVal) / Math.Abs(rightVal) : 0.0;
                }
                return 0.0;
            }

            if (buckets == null || buckets.Count == 0) return 0.0;

            double sum = 0.0;
            int rowCount = 0;
            double deltaTotal = 0.0;
            double minVal = double.MaxValue;
            double maxVal = double.MinValue;
            HashSet<string> uniq = mi.Aggregation == AggKind.COUNT_DISTINCT
                ? new HashSet<string>(StringComparer.OrdinalIgnoreCase)
                : null;

            for (int b = 0; b < buckets.Count; b++)
            {
                BucketSliceItem bk = buckets[b];
                string semKey = BuildDefaultIntersectionKey(ds.DatasetId, bk.RowKey, bk.ColKey, mi.FieldKey);
                double savedDelta = 0.0, unsavedDelta = 0.0;
                binding.SavedPlanningDeltaBySemanticKey.TryGetValue(semKey, out savedDelta);
                binding.UnsavedPlanningDeltaBySemanticKey.TryGetValue(semKey, out unsavedDelta);
                double bucketDelta = savedDelta + unsavedDelta;
                deltaTotal += bucketDelta;

                List<Dictionary<string, object>> rList = bk.Rows;
                if (rList == null || rList.Count == 0)
                {
                    if (Math.Abs(bucketDelta) > 1e-12)
                    {
                        if (bucketDelta < minVal) minVal = bucketDelta;
                        if (bucketDelta > maxVal) maxVal = bucketDelta;
                    }
                    continue;
                }

                double bucketRawMin = double.MaxValue;
                double bucketRawMax = double.MinValue;
                for (int i = 0; i < rList.Count; i++)
                {
                    Dictionary<string, object> rec = rList[i];
                    rowCount++;
                    if (uniq != null)
                    {
                        if (rec.ContainsKey(mi.FieldKey) && rec[mi.FieldKey] != null)
                            uniq.Add(Convert.ToString(rec[mi.FieldKey]));
                    }
                    else
                    {
                        double v = rec.ContainsKey(mi.FieldKey) ? ToDouble(rec[mi.FieldKey]) : 0.0;
                        sum += v;
                        if (v < bucketRawMin) bucketRawMin = v;
                        if (v > bucketRawMax) bucketRawMax = v;
                    }
                }
                if (bucketRawMin != double.MaxValue)
                {
                    double adjMin = bucketRawMin + bucketDelta;
                    double adjMax = bucketRawMax + bucketDelta;
                    if (adjMin < minVal) minVal = adjMin;
                    if (adjMax > maxVal) maxVal = adjMax;
                }
            }

            if (mi.Aggregation == AggKind.COUNT) return rowCount + deltaTotal;
            if (mi.Aggregation == AggKind.COUNT_DISTINCT) return (uniq != null ? uniq.Count : 0) + deltaTotal;
            if (mi.Aggregation == AggKind.AVG) return rowCount > 0 ? (sum + deltaTotal) / rowCount : deltaTotal;
            if (mi.Aggregation == AggKind.MIN) return minVal == double.MaxValue ? 0.0 : minVal;
            if (mi.Aggregation == AggKind.MAX) return maxVal == double.MinValue ? 0.0 : maxVal;
            return sum + deltaTotal;
        }

        private static double EvaluateMeasureWithPlanning(
            AnalysisDataset ds,
            SheetReportBinding binding,
            SelectedMeasureItem mi,
            List<Dictionary<string, object>> bucketRows,
            string rowKey,
            string colKey
        )
        {
            if (mi.IsCustomCalc && mi.CustomCalc != null)
            {
                CustomCalculatedMeasure cc = mi.CustomCalc;
                SelectedMeasureItem leftItem = new SelectedMeasureItem { FieldKey = cc.LeftMeasureKey, Aggregation = cc.LeftAgg };
                double leftVal = EvaluateMeasureWithPlanning(ds, binding, leftItem, bucketRows, rowKey, colKey);
                double rightVal = cc.UseConstantRight
                    ? cc.ConstantRight
                    : EvaluateMeasureWithPlanning(ds, binding, new SelectedMeasureItem { FieldKey = cc.RightMeasureKey, Aggregation = cc.RightAgg }, bucketRows, rowKey, colKey);

                switch (cc.Operator)
                {
                    case CalcOperator.Add: return leftVal + rightVal;
                    case CalcOperator.Subtract: return leftVal - rightVal;
                    case CalcOperator.Multiply: return leftVal * rightVal;
                    case CalcOperator.Divide: return Math.Abs(rightVal) > 1e-9 ? leftVal / rightVal : 0.0;
                    case CalcOperator.PctVariance: return Math.Abs(rightVal) > 1e-9 ? (leftVal - rightVal) / Math.Abs(rightVal) : 0.0;
                }
            }

            double baseVal = 0.0;
            if (bucketRows != null && bucketRows.Count > 0)
            {
                if (mi.Aggregation == AggKind.COUNT)
                {
                    baseVal = bucketRows.Count;
                }
                else if (mi.Aggregation == AggKind.COUNT_DISTINCT)
                {
                    HashSet<string> uniq = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    for (int i = 0; i < bucketRows.Count; i++)
                    {
                        if (bucketRows[i].ContainsKey(mi.FieldKey) && bucketRows[i][mi.FieldKey] != null)
                            uniq.Add(Convert.ToString(bucketRows[i][mi.FieldKey]));
                    }
                    baseVal = uniq.Count;
                }
                else
                {
                    double sum = 0, min = double.MaxValue, max = double.MinValue;
                    for (int i = 0; i < bucketRows.Count; i++)
                    {
                        double v = bucketRows[i].ContainsKey(mi.FieldKey) ? ToDouble(bucketRows[i][mi.FieldKey]) : 0.0;
                        sum += v;
                        if (v < min) min = v;
                        if (v > max) max = v;
                    }
                    if (mi.Aggregation == AggKind.AVG) baseVal = sum / bucketRows.Count;
                    else if (mi.Aggregation == AggKind.MIN) baseVal = min == double.MaxValue ? 0 : min;
                    else if (mi.Aggregation == AggKind.MAX) baseVal = max == double.MinValue ? 0 : max;
                    else baseVal = sum;
                }
            }

            string semKey = BuildDefaultIntersectionKey(ds.DatasetId, rowKey, colKey, mi.FieldKey);
            double savedDelta = 0, unsavedDelta = 0;
            binding.SavedPlanningDeltaBySemanticKey.TryGetValue(semKey, out savedDelta);
            binding.UnsavedPlanningDeltaBySemanticKey.TryGetValue(semKey, out unsavedDelta);
            return baseVal + savedDelta + unsavedDelta;
        }

        private static string FormatMemberLabel(
            AnalysisDataset ds,
            DataColumnDef col,
            Dictionary<string, object> row,
            string rawText,
            MemberDisplayMode mode
        )
        {
            if (string.IsNullOrEmpty(col.CodeColumnKey) || !row.ContainsKey(col.CodeColumnKey))
                return rawText ?? "";
            string code = Convert.ToString(row[col.CodeColumnKey]) ?? "";
            if (string.IsNullOrEmpty(code)) return rawText ?? "";
            switch (mode)
            {
                case MemberDisplayMode.KeyOnly: return code;
                case MemberDisplayMode.KeyAndText: return code + " - " + rawText;
                case MemberDisplayMode.TextAndKey: return rawText + " (" + code + ")";
                default: return rawText ?? "";
            }
        }

        private static string FormatMeasureHeaderTitle(string baseLabel, DynamicCalcKind dyn)
        {
            if (dyn == DynamicCalcKind.PctOfColTotal) return baseLabel + " (占比%)";
            if (dyn == DynamicCalcKind.RankDesc) return baseLabel + " (排名)";
            if (dyn == DynamicCalcKind.RunningSum) return baseLabel + " (累计)";
            if (dyn == DynamicCalcKind.NormalizeFirstRow100) return baseLabel + " (首行=100)";
            return baseLabel;
        }

        private static int EvaluateExceptionLevel(AlertThresholdRule rule, string measureKey, double val)
        {
            if (rule == null || !rule.Enabled) return 0;
            if (!string.IsNullOrEmpty(rule.MeasureKey) && !string.Equals(rule.MeasureKey, measureKey, StringComparison.OrdinalIgnoreCase))
                return 0;
            if (val <= rule.BadBelowValue) return 3;
            if (val >= rule.GoodAboveValue) return 1;
            return 2;
        }

        public static double ToDouble(object v)
        {
            if (v == null) return 0.0;
            if (v is double) return (double)v;
            if (v is int) return (int)v;
            double d;
            if (double.TryParse(Convert.ToString(v), NumberStyles.Any, CultureInfo.InvariantCulture, out d))
                return d;
            return 0.0;
        }

        /// <summary>
        /// Scans live Excel worksheet cells against rendered metadata to process user manual planning inputs:
        /// - Leaf DataCell edits -> direct planning delta (respecting Lock Cells)
        /// - RowTotal / GrandTotal edits -> Top-Down Proportional Disaggregation across unlocked leaf cells!
        /// </summary>
        public static string CaptureAndRecalculateSheetEdits(
            Excel.Worksheet ws,
            AnalysisDataset ds,
            SheetReportBinding binding
        )
        {
            if (binding.WorkStatus == WorkStatusState.Approved)
            {
                return "当前工作状态为【已审批锁定】，禁止修改计划数据（请先在“工作状态”切换为草稿）。";
            }
            if (binding.CurrentLayout.DynamicCalc != DynamicCalcKind.None)
            {
                return "当前处于动态占比/排名视图，请先恢复原始度量数值后再执行计划重算。";
            }

            double currencyFactor = binding.CurrentLayout.Prompts != null && binding.CurrentLayout.Prompts.CurrencyFactor > 0
                ? binding.CurrentLayout.Prompts.CurrencyFactor
                : 1.0;
            double scaleDiv = binding.CurrentLayout.ScalingDivisor > 0 ? binding.CurrentLayout.ScalingDivisor : 1.0;
            double toRawMultiplier = scaleDiv / currencyFactor;

            int leafEdits = 0;
            int topDownCount = 0;
            int lockedSkipped = 0;

            // Collect leaf cells grouped by measure & row for top-down disaggregation
            List<CellSemanticMeta> allDataCells = new List<CellSemanticMeta>();
            foreach (KeyValuePair<string, CellSemanticMeta> kv in binding.RenderedCellsByA1)
            {
                if (kv.Value.CellRole == RenderedCellRole.DataCell && !string.IsNullOrEmpty(kv.Value.SemanticIntersectionKey))
                {
                    allDataCells.Add(kv.Value);
                }
            }

            // 1. Check leaf DataCells first (and remember explicitly edited keys + sheet values)
            Dictionary<string, double> editedLeafSheetValByKey = new Dictionary<string, double>(StringComparer.OrdinalIgnoreCase);
            foreach (CellSemanticMeta meta in allDataCells)
            {
                Excel.Range cell = ws.Range[meta.AddressA1];
                double sheetVal = ToDouble(cell.Value2);
                if (Math.Abs(sheetVal - meta.NumericValue) > 0.004)
                {
                    if (binding.LockedSemanticKeys.Contains(meta.SemanticIntersectionKey))
                    {
                        lockedSkipped++;
                        continue;
                    }
                    double deltaDisplay = sheetVal - meta.NumericValue;
                    double deltaRaw = Math.Round(deltaDisplay * toRawMultiplier, 4);
                    double existing = 0;
                    binding.UnsavedPlanningDeltaBySemanticKey.TryGetValue(meta.SemanticIntersectionKey, out existing);
                    binding.UnsavedPlanningDeltaBySemanticKey[meta.SemanticIntersectionKey] = Math.Round(existing + deltaRaw, 4);
                    editedLeafSheetValByKey[meta.SemanticIntersectionKey] = sheetVal;
                    leafEdits++;
                }
            }

            // 2. Check Total cells (RowTotal / ColTotal / GrandTotal) for Top-Down Proportional Disaggregation!
            foreach (KeyValuePair<string, CellSemanticMeta> kv in binding.RenderedCellsByA1)
            {
                CellSemanticMeta tMeta = kv.Value;
                if (tMeta.CellRole != RenderedCellRole.RowTotalCell &&
                    tMeta.CellRole != RenderedCellRole.GrandTotalCell &&
                    tMeta.CellRole != RenderedCellRole.ColTotalCell)
                    continue;

                Excel.Range cell = ws.Range[tMeta.AddressA1];
                double targetTotalDisplay = ToDouble(cell.Value2);
                if (Math.Abs(targetTotalDisplay - tMeta.NumericValue) <= 0.005)
                    continue;

                // Collect strictly matching leaf cells for THIS total's exact axis scope
                List<CellSemanticMeta> unlockedLeaves = new List<CellSemanticMeta>();
                double lockedOrFixedSumDisplay = 0.0;
                double unlockedAbsWeightSum = 0.0;
                double unlockedSignedSumDisplay = 0.0;

                for (int i = 0; i < allDataCells.Count; i++)
                {
                    CellSemanticMeta leaf = allDataCells[i];
                    if (!string.Equals(leaf.MeasureKey, tMeta.MeasureKey, StringComparison.OrdinalIgnoreCase))
                        continue;
                    if (tMeta.CellRole == RenderedCellRole.RowTotalCell &&
                        !string.Equals(leaf.RowTupleKey, tMeta.RowTupleKey, StringComparison.OrdinalIgnoreCase))
                        continue;
                    if (tMeta.CellRole == RenderedCellRole.ColTotalCell &&
                        !string.Equals(leaf.ColTupleKey, tMeta.ColTupleKey, StringComparison.OrdinalIgnoreCase))
                        continue;

                    double manualVal;
                    if (editedLeafSheetValByKey.TryGetValue(leaf.SemanticIntersectionKey, out manualVal))
                    {
                        // User explicitly set this leaf in the same pass — preserve it and subtract from total target!
                        lockedOrFixedSumDisplay += manualVal;
                    }
                    else if (binding.LockedSemanticKeys.Contains(leaf.SemanticIntersectionKey))
                    {
                        lockedOrFixedSumDisplay += leaf.NumericValue;
                        lockedSkipped++;
                    }
                    else
                    {
                        unlockedLeaves.Add(leaf);
                        unlockedAbsWeightSum += Math.Abs(leaf.NumericValue);
                        unlockedSignedSumDisplay += leaf.NumericValue;
                    }
                }

                if (unlockedLeaves.Count > 0)
                {
                    double remainingTargetDisplay = targetTotalDisplay - lockedOrFixedSumDisplay;
                    bool useProportional = Math.Abs(unlockedSignedSumDisplay) > 1e-9 && unlockedAbsWeightSum > 1e-9;
                    double[] allocatedDisplayDeltas = new double[unlockedLeaves.Count];
                    double allocatedTotalDisplay = 0.0;
                    int largestIdx = 0;
                    double largestWeight = -1.0;

                    for (int i = 0; i < unlockedLeaves.Count; i++)
                    {
                        CellSemanticMeta leaf = unlockedLeaves[i];
                        double weight = Math.Abs(leaf.NumericValue);
                        if (weight > largestWeight)
                        {
                            largestWeight = weight;
                            largestIdx = i;
                        }
                        double newLeafDisplay = useProportional
                            ? remainingTargetDisplay * (leaf.NumericValue / unlockedSignedSumDisplay)
                            : remainingTargetDisplay / unlockedLeaves.Count;
                        double dDisp = Math.Round(newLeafDisplay - leaf.NumericValue, 2);
                        allocatedDisplayDeltas[i] = dDisp;
                        allocatedTotalDisplay += dDisp;
                    }

                    // Adjust residual penny rounding onto largest unlocked leaf so total reconciles to 0.01
                    double neededDeltaDisplay = Math.Round(remainingTargetDisplay - unlockedSignedSumDisplay, 2);
                    double residualDisplay = Math.Round(neededDeltaDisplay - allocatedTotalDisplay, 2);
                    if (Math.Abs(residualDisplay) >= 0.005 && Math.Abs(residualDisplay) <= 0.10)
                    {
                        allocatedDisplayDeltas[largestIdx] = Math.Round(allocatedDisplayDeltas[largestIdx] + residualDisplay, 2);
                    }

                    for (int i = 0; i < unlockedLeaves.Count; i++)
                    {
                        CellSemanticMeta leaf = unlockedLeaves[i];
                        double deltaRaw = Math.Round(allocatedDisplayDeltas[i] * toRawMultiplier, 4);
                        double existing = 0.0;
                        binding.UnsavedPlanningDeltaBySemanticKey.TryGetValue(leaf.SemanticIntersectionKey, out existing);
                        binding.UnsavedPlanningDeltaBySemanticKey[leaf.SemanticIntersectionKey] = Math.Round(existing + deltaRaw, 4);
                    }
                    topDownCount++;
                }
            }

            return string.Format(
                "计划重新计算完成：明细调整 {0} 处，总计自顶向下按比例分摊 {1} 处（已自动保护锁定单元格 {2} 处）。",
                leafEdits, topDownCount, lockedSkipped
            );
        }
    }

    /// <summary>
    /// Generates human-readable + SQL + Excel/Algebraic Formula explanations for every field,
    /// custom calculation, dynamic calculation, and worksheet cell intersection on mouse hover.
    /// </summary>
    public static class FieldLogicExplainer
    {
        public static bool FieldDescriptionsEnabled = PersistenceStore.LoadFieldDescEnabled();

        public static void BuildCustomCalcFormulaAndSql(
            AnalysisDataset ds,
            CustomCalculatedMeasure cc,
            out string formulaText,
            out string sqlExprText
        )
        {
            formulaText = "";
            sqlExprText = "";
            if (cc == null) return;

            DataColumnDef leftCol = ds != null ? ds.FindColumn(cc.LeftMeasureKey) : null;
            DataColumnDef rightCol = (!cc.UseConstantRight && ds != null) ? ds.FindColumn(cc.RightMeasureKey) : null;
            string leftName = leftCol != null ? leftCol.DisplayName : cc.LeftMeasureKey;
            string rightName = cc.UseConstantRight
                ? cc.ConstantRight.ToString(CultureInfo.InvariantCulture)
                : (rightCol != null ? rightCol.DisplayName : cc.RightMeasureKey);

            string leftSqlCol = leftCol != null && !string.IsNullOrEmpty(leftCol.SourceColumnName) ? leftCol.SourceColumnName : cc.LeftMeasureKey;
            string leftSqlAgg = BuildAggSqlExpr(leftSqlCol, cc.LeftAgg);
            string rightSqlExpr = cc.UseConstantRight
                ? cc.ConstantRight.ToString(CultureInfo.InvariantCulture)
                : BuildAggSqlExpr((rightCol != null && !string.IsNullOrEmpty(rightCol.SourceColumnName) ? rightCol.SourceColumnName : cc.RightMeasureKey), cc.RightAgg);

            switch (cc.Operator)
            {
                case CalcOperator.Add:
                    formulaText = string.Format("{0} = [{1}] + [{2}]", cc.Name, leftName, rightName);
                    sqlExprText = string.Format("({0} + {1})", leftSqlAgg, rightSqlExpr);
                    break;
                case CalcOperator.Subtract:
                    formulaText = string.Format("{0} = [{1}] - [{2}]", cc.Name, leftName, rightName);
                    sqlExprText = string.Format("({0} - {1})", leftSqlAgg, rightSqlExpr);
                    break;
                case CalcOperator.Multiply:
                    formulaText = string.Format("{0} = [{1}] × [{2}]", cc.Name, leftName, rightName);
                    sqlExprText = string.Format("({0} * {1})", leftSqlAgg, rightSqlExpr);
                    break;
                case CalcOperator.Divide:
                    formulaText = string.Format("{0} = IFERROR([{1}] / [{2}], 0)", cc.Name, leftName, rightName);
                    sqlExprText = string.Format("CASE WHEN ABS({1}) > 1e-9 THEN {0} / {1} ELSE 0 END", leftSqlAgg, rightSqlExpr);
                    break;
                case CalcOperator.PctVariance:
                    formulaText = string.Format("{0} = IFERROR(([{1}] - [{2}]) / ABS([{2}]), 0)", cc.Name, leftName, rightName);
                    sqlExprText = string.Format("CASE WHEN ABS({1}) > 1e-9 THEN ({0} - {1}) / ABS({1}) ELSE 0 END", leftSqlAgg, rightSqlExpr);
                    break;
            }
        }

        public static string BuildHoverExplanation(
            AnalysisDataset ds,
            SheetReportBinding binding,
            DataColumnDef col,
            SelectedMeasureItem measure,
            CellSemanticMeta cellMeta
        )
        {
            LayoutSnapshot lay = binding != null && binding.CurrentLayout != null ? binding.CurrentLayout : new LayoutSnapshot();
            string tableName = ds != null
                ? (ds.SourceType == "MYSQL"
                    ? ds.Name.Replace("MySQL: ", "")
                    : (col != null && !string.IsNullOrEmpty(col.SourceTableOrFile) ? col.SourceTableOrFile : ds.Name))
                : "dataset";

            List<string> whereParts = BuildActiveWhereClauses(ds, lay, cellMeta);
            List<string> groupByCols = new List<string>();
            for (int i = 0; i < lay.RowDimensions.Count; i++) groupByCols.Add(ResolveColSqlName(ds, lay.RowDimensions[i]));
            for (int i = 0; i < lay.ColDimensions.Count; i++) groupByCols.Add(ResolveColSqlName(ds, lay.ColDimensions[i]));

            if (measure != null && measure.IsCustomCalc && measure.CustomCalc != null)
            {
                string fStr, sExpr;
                BuildCustomCalcFormulaAndSql(ds, measure.CustomCalc, out fStr, out sExpr);
                string dynNote = AppendDynamicAndScaleSuffix(lay, fStr);
                string sql = FormatSelectSql(sExpr + " AS `" + measure.Label + "`", tableName, whereParts, groupByCols);
                return string.Format(
                    "【字段】{0} (自定义计算度量)\r\n" +
                    "【来源】{1}\r\n" +
                    "【公式】{2}\r\n" +
                    "【SQL】\r\n{3}\r\n" +
                    "【逻辑说明】基于多维聚合结果实时二次运算，切换筛选/展开层级/计划重算时同步自动更新。",
                    measure.Label, tableName, dynNote, sql
                );
            }

            bool treatAsMeasure = measure != null || (col != null && col.Role == FieldSemanticRole.Measure);
            if (treatAsMeasure)
            {
                string mKey = measure != null ? measure.FieldKey : col.Key;
                string mName = measure != null ? measure.Label : col.DisplayName;
                AggKind agg = measure != null ? measure.Aggregation : (col != null && col.IsPercent ? AggKind.AVG : AggKind.SUM);
                string sqlCol = col != null && !string.IsNullOrEmpty(col.SourceColumnName) ? col.SourceColumnName : mKey;
                string aggSqlExpr = BuildAggSqlExpr(sqlCol, agg);

                if (lay.DynamicCalc == DynamicCalcKind.PctOfColTotal)
                {
                    aggSqlExpr = string.Format("({0} / NULLIF(SUM({0}) OVER(), 0))", aggSqlExpr);
                }
                else if (lay.DynamicCalc == DynamicCalcKind.RankDesc)
                {
                    aggSqlExpr = string.Format("RANK() OVER (ORDER BY {0} DESC)", aggSqlExpr);
                }
                else if (lay.DynamicCalc == DynamicCalcKind.RunningSum)
                {
                    aggSqlExpr = string.Format("SUM({0}) OVER (ORDER BY {1})", aggSqlExpr, groupByCols.Count > 0 ? groupByCols[0] : sqlCol);
                }

                string baseFormula = (col != null && !string.IsNullOrEmpty(col.FormulaExpression))
                    ? col.FormulaExpression
                    : string.Format("={0}({1})", agg, sqlCol);
                if (measure != null && measure.Aggregation != AggKind.SUM && baseFormula.StartsWith("=SUM("))
                {
                    baseFormula = string.Format("={0}({1})（当前在面板中已切换为 {0} 聚合）", agg, mName);
                }
                if (cellMeta != null && cellMeta.ColTupleKey == "__ROW_TOTAL__")
                {
                    baseFormula = string.Format("横向行汇总：=SUM(当前行所有列切片 [{0}])；计划模式下修改此格将自顶向下按比例分摊至未锁定明细！", mName);
                }
                baseFormula = AppendDynamicAndScaleSuffix(lay, baseFormula);

                string fullSql = FormatSelectSql(aggSqlExpr + " AS `" + mName + "`", tableName, whereParts, groupByCols);
                string logicNote = (col != null && !string.IsNullOrEmpty(col.LogicDescription))
                    ? col.LogicDescription
                    : string.Format("按当前行/列维度交点对字段 [{0}] 执行 {1} 聚合。", mName, agg);

                return string.Format(
                    "【字段】{0} (度量 · {1})\r\n" +
                    "【来源】{2}.{3}\r\n" +
                    "【公式】{4}\r\n" +
                    "【SQL】\r\n{5}\r\n" +
                    "【逻辑说明】{6}",
                    mName, agg,
                    tableName, sqlCol,
                    baseFormula,
                    fullSql,
                    logicNote
                );
            }

            if (col != null)
            {
                string srcCol = !string.IsNullOrEmpty(col.SourceColumnName) ? col.SourceColumnName : col.Key;
                string colSqlExpr = !string.IsNullOrEmpty(col.SqlExpression) ? col.SqlExpression : ("`" + srcCol + "`");
                string roleTxt = col.Role == FieldSemanticRole.Identifier ? "@文本标识" : (col.IsDate ? "日期维度" : "分析维度");
                string axisPos = "自由备选列";
                if (lay.IsDetailMode)
                {
                    if (lay.RowDimensions.Contains(col.Key) || lay.ColDimensions.Contains(col.Key)) axisPos = "明细输出列";
                }
                else
                {
                    if (lay.RowDimensions.Contains(col.Key)) axisPos = "行维度轴 (GROUP BY 行)";
                    else if (lay.ColDimensions.Contains(col.Key)) axisPos = "列维度轴 (GROUP BY 列)";
                }

                string dimSql = string.Format(
                    "SELECT DISTINCT {0} AS `{1}`\r\nFROM `{2}`{3}{4};",
                    colSqlExpr,
                    col.DisplayName,
                    tableName,
                    whereParts.Count > 0 ? "\r\nWHERE " + string.Join("\r\n  AND ", whereParts.ToArray()) : "",
                    col.Role != FieldSemanticRole.Identifier ? ("\r\nGROUP BY " + colSqlExpr) : ""
                );

                string formulaTxt = !string.IsNullOrEmpty(col.FormulaExpression)
                    ? col.FormulaExpression
                    : string.Format("按字段 [{0}] 成员分组归集", col.DisplayName);
                if (!string.IsNullOrEmpty(col.ChildHierarchyKey))
                {
                    DataColumnDef child = ds != null ? ds.FindColumn(col.ChildHierarchyKey) : null;
                    if (child != null) formulaTxt += "  |  可向下展开子级: " + child.DisplayName;
                }
                string logicTxt = !string.IsNullOrEmpty(col.LogicDescription)
                    ? col.LogicDescription
                    : string.Format("维度字段 [{0}]（当前位置：{1}）。", col.DisplayName, axisPos);

                return string.Format(
                    "【字段】{0} ({1} · {2})\r\n" +
                    "【来源】{3}.{4}\r\n" +
                    "【公式/规则】{5}\r\n" +
                    "【SQL】\r\n{6}\r\n" +
                    "【逻辑说明】{7}",
                    col.DisplayName, roleTxt, axisPos,
                    tableName, srcCol,
                    formulaTxt,
                    dimSql,
                    logicTxt
                );
            }

            return "";
        }

        private static string ResolveColSqlName(AnalysisDataset ds, string key)
        {
            DataColumnDef c = ds != null ? ds.FindColumn(key) : null;
            return c != null && !string.IsNullOrEmpty(c.SourceColumnName) ? c.SourceColumnName : key;
        }

        private static string BuildAggSqlExpr(string sqlCol, AggKind agg)
        {
            switch (agg)
            {
                case AggKind.AVG: return string.Format("COALESCE(AVG(`{0}`), 0)", sqlCol);
                case AggKind.COUNT: return string.Format("COUNT(`{0}`)", sqlCol);
                case AggKind.COUNT_DISTINCT: return string.Format("COUNT(DISTINCT `{0}`)", sqlCol);
                case AggKind.MIN: return string.Format("MIN(`{0}`)", sqlCol);
                case AggKind.MAX: return string.Format("MAX(`{0}`)", sqlCol);
                default: return string.Format("COALESCE(SUM(`{0}`), 0)", sqlCol);
            }
        }

        private static string AppendDynamicAndScaleSuffix(LayoutSnapshot lay, string baseFormula)
        {
            List<string> mods = new List<string>();
            if (lay.Prompts != null && Math.Abs(lay.Prompts.CurrencyFactor - 1.0) > 1e-6)
                mods.Add(string.Format("× 汇率({0})", lay.Prompts.CurrencyFactor));
            if (lay.ScalingDivisor > 1.0)
                mods.Add(string.Format("÷ {0:N0}(缩放)", lay.ScalingDivisor));

            string result = mods.Count > 0 ? string.Format("({0}) {1}", baseFormula, string.Join(" ", mods.ToArray())) : baseFormula;
            if (lay.DynamicCalc == DynamicCalcKind.PctOfColTotal) result += "  ➔  当前值 ÷ 列总计 × 100%";
            else if (lay.DynamicCalc == DynamicCalcKind.RankDesc) result += "  ➔  列内降序排名 RANK()";
            else if (lay.DynamicCalc == DynamicCalcKind.RunningSum) result += "  ➔  逐行累计 SUM() OVER";
            return result;
        }

        private static List<string> BuildActiveWhereClauses(AnalysisDataset ds, LayoutSnapshot lay, CellSemanticMeta cellMeta)
        {
            List<string> wheres = new List<string>();
            if (lay.Prompts != null)
            {
                if (!string.IsNullOrEmpty(lay.Prompts.RegionFilter) && lay.Prompts.RegionFilter != "ALL")
                    wheres.Add(string.Format("region LIKE '%{0}%'", lay.Prompts.RegionFilter));
                if (!string.IsNullOrEmpty(lay.Prompts.PeriodFrom))
                    wheres.Add(string.Format("period_ym >= '{0}'", lay.Prompts.PeriodFrom));
                if (!string.IsNullOrEmpty(lay.Prompts.PeriodTo))
                    wheres.Add(string.Format("period_ym <= '{0}'", lay.Prompts.PeriodTo));
            }
            foreach (KeyValuePair<string, HashSet<string>> kv in lay.AllowedMembersByField)
            {
                if (kv.Value == null || kv.Value.Count == 0) continue;
                List<string> quoted = new List<string>();
                foreach (string v in kv.Value) quoted.Add("'" + v + "'");
                wheres.Add(string.Format("`{0}` IN ({1})", ResolveColSqlName(ds, kv.Key), string.Join(", ", quoted.ToArray())));
            }
            foreach (KeyValuePair<string, HashSet<string>> kv in lay.ExcludedMembersByField)
            {
                if (kv.Value == null || kv.Value.Count == 0) continue;
                List<string> quoted = new List<string>();
                foreach (string v in kv.Value) quoted.Add("'" + v + "'");
                wheres.Add(string.Format("`{0}` NOT IN ({1})", ResolveColSqlName(ds, kv.Key), string.Join(", ", quoted.ToArray())));
            }
            if (cellMeta != null && cellMeta.DimensionFilterContext != null)
            {
                foreach (KeyValuePair<string, string> kv in cellMeta.DimensionFilterContext)
                {
                    wheres.Add(string.Format("`{0}` = '{1}'", ResolveColSqlName(ds, kv.Key), kv.Value));
                }
            }
            return wheres;
        }

        private static string FormatSelectSql(string selectProj, string tableName, List<string> wheres, List<string> groupBys)
        {
            StringBuilder sb = new StringBuilder();
            if (groupBys.Count > 0)
                sb.AppendFormat("SELECT {0}, {1}\r\nFROM `{2}`", string.Join(", ", groupBys.ToArray()), selectProj, tableName);
            else
                sb.AppendFormat("SELECT {0}\r\nFROM `{1}`", selectProj, tableName);

            if (wheres.Count > 0)
                sb.AppendFormat("\r\nWHERE {0}", string.Join("\r\n  AND ", wheres.ToArray()));
            if (groupBys.Count > 0)
                sb.AppendFormat("\r\nGROUP BY {0}", string.Join(", ", groupBys.ToArray()));
            sb.Append(";");
            return sb.ToString();
        }
    }

    public static class PersistenceStore
    {
        private static string GetStoreDir()
        {
            string dir = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "DatabaseAnalysisExcel"
            );
            if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);
            return dir;
        }

        public static Dictionary<string, SemanticCommentEntry> LoadComments()
        {
            Dictionary<string, SemanticCommentEntry> map = new Dictionary<string, SemanticCommentEntry>(StringComparer.OrdinalIgnoreCase);
            string path = Path.Combine(GetStoreDir(), "native_semantic_comments.json");
            if (!File.Exists(path)) return map;
            try
            {
                JavaScriptSerializer js = new JavaScriptSerializer();
                List<SemanticCommentEntry> list = js.Deserialize<List<SemanticCommentEntry>>(File.ReadAllText(path, Encoding.UTF8));
                if (list != null)
                {
                    for (int i = 0; i < list.Count; i++)
                    {
                        if (!string.IsNullOrEmpty(list[i].SemanticKey))
                            map[list[i].SemanticKey] = list[i];
                    }
                }
            }
            catch { }
            return map;
        }

        public static void SaveComments(Dictionary<string, SemanticCommentEntry> map)
        {
            string path = Path.Combine(GetStoreDir(), "native_semantic_comments.json");
            JavaScriptSerializer js = new JavaScriptSerializer();
            List<SemanticCommentEntry> list = new List<SemanticCommentEntry>(map.Values);
            File.WriteAllText(path, js.Serialize(list), Encoding.UTF8);
        }

        public static List<SavedPromptVariant> LoadVariants()
        {
            string path = Path.Combine(GetStoreDir(), "native_prompt_variants.json");
            if (!File.Exists(path)) return new List<SavedPromptVariant>();
            try
            {
                JavaScriptSerializer js = new JavaScriptSerializer();
                return js.Deserialize<List<SavedPromptVariant>>(File.ReadAllText(path, Encoding.UTF8)) ?? new List<SavedPromptVariant>();
            }
            catch
            {
                return new List<SavedPromptVariant>();
            }
        }

        public static void SaveVariants(List<SavedPromptVariant> variants)
        {
            string path = Path.Combine(GetStoreDir(), "native_prompt_variants.json");
            JavaScriptSerializer js = new JavaScriptSerializer();
            File.WriteAllText(path, js.Serialize(variants), Encoding.UTF8);
        }

        public static Dictionary<string, double> LoadSavedPlanningDeltas(string datasetId)
        {
            Dictionary<string, double> outMap = new Dictionary<string, double>(StringComparer.OrdinalIgnoreCase);
            string path = Path.Combine(GetStoreDir(), "native_planning_deltas.json");
            if (!File.Exists(path)) return outMap;
            try
            {
                JavaScriptSerializer js = new JavaScriptSerializer();
                Dictionary<string, object> all = js.Deserialize<Dictionary<string, object>>(File.ReadAllText(path, Encoding.UTF8));
                if (all != null)
                {
                    foreach (KeyValuePair<string, object> kv in all)
                    {
                        if (kv.Key.StartsWith(datasetId + "|", StringComparison.OrdinalIgnoreCase))
                        {
                            outMap[kv.Key] = OlapAndPlanningEngine.ToDouble(kv.Value);
                        }
                    }
                }
            }
            catch { }
            return outMap;
        }

        public static void PersistPlanningDeltas(string datasetId, Dictionary<string, double> datasetDeltas)
        {
            string path = Path.Combine(GetStoreDir(), "native_planning_deltas.json");
            JavaScriptSerializer js = new JavaScriptSerializer();
            Dictionary<string, object> all = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
            if (File.Exists(path))
            {
                try
                {
                    Dictionary<string, object> existing = js.Deserialize<Dictionary<string, object>>(File.ReadAllText(path, Encoding.UTF8));
                    if (existing != null)
                    {
                        foreach (KeyValuePair<string, object> kv in existing)
                        {
                            if (!kv.Key.StartsWith(datasetId + "|", StringComparison.OrdinalIgnoreCase))
                                all[kv.Key] = kv.Value;
                        }
                    }
                }
                catch { }
            }
            foreach (KeyValuePair<string, double> kv in datasetDeltas)
            {
                all[kv.Key] = kv.Value;
            }
            File.WriteAllText(path, js.Serialize(all), Encoding.UTF8);
        }

        public static bool LoadFieldDescEnabled()
        {
            string path = Path.Combine(GetStoreDir(), "ui_prefs.json");
            if (!File.Exists(path)) return true;
            try
            {
                JavaScriptSerializer js = new JavaScriptSerializer();
                Dictionary<string, object> map = js.Deserialize<Dictionary<string, object>>(File.ReadAllText(path, Encoding.UTF8));
                if (map != null && map.ContainsKey("fieldDescriptionsEnabled") && map["fieldDescriptionsEnabled"] != null)
                {
                    bool b;
                    if (bool.TryParse(Convert.ToString(map["fieldDescriptionsEnabled"]), out b)) return b;
                }
            }
            catch { }
            return true;
        }

        public static void SaveFieldDescEnabled(bool enabled)
        {
            try
            {
                string path = Path.Combine(GetStoreDir(), "ui_prefs.json");
                JavaScriptSerializer js = new JavaScriptSerializer();
                Dictionary<string, object> map = new Dictionary<string, object>();
                map["fieldDescriptionsEnabled"] = enabled;
                File.WriteAllText(path, js.Serialize(map), Encoding.UTF8);
            }
            catch { }
        }
    }
}
