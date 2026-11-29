using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Net;
using System.Net.Security;
using System.Runtime.InteropServices;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using System.Text.RegularExpressions;
using System.Web.Script.Serialization;
using Microsoft.Office.Core;
using Excel = Microsoft.Office.Interop.Excel;

namespace DataPrism.ExcelAddin
{
    public class LocalExcelCleanConfig
    {
        public int ManualHeaderRow { get; set; } // 0 = AUTO, >=1 = 1-based row
        public bool ExpandMergedCells { get; set; }
        public bool FillDownBlankHierarchy { get; set; }
        public bool StripManualSummaryRows { get; set; }
        public bool DeriveYearMonth { get; set; }
        public Dictionary<string, FieldSemanticRole> RoleOverrides { get; set; }

        public LocalExcelCleanConfig()
        {
            ManualHeaderRow = 0;
            ExpandMergedCells = true;
            FillDownBlankHierarchy = true;
            StripManualSummaryRows = true;
            DeriveYearMonth = true;
            RoleOverrides = new Dictionary<string, FieldSemanticRole>(StringComparer.OrdinalIgnoreCase);
        }
    }

    public static class DataProvidersAndGovernance
    {
        private static readonly Regex PlainNumRe = new Regex(@"^[+-]?\d+(?:\.\d+)?$", RegexOptions.Compiled);
        private static readonly Regex CurrencyOrCommaRe = new Regex(
            @"^[+-]?\s*(?:¥|￥|\$|€|£|RMB|USD|CNY)?\s*\(?[+-]?\d{1,3}(?:,\d{3})+(?:\.\d+)?\)?$|^[+-]?\s*(?:¥|￥|\$|€|£|RMB|USD|CNY)\s*\(?[+-]?\d+(?:\.\d+)?\)?$|^\(\s*\d[\d,]*(?:\.\d+)?\s*\)$|^（\s*\d[\d,]*(?:\.\d+)?\s*）$",
            RegexOptions.Compiled | RegexOptions.IgnoreCase
        );
        private static readonly Regex PercentRe = new Regex(@"^([+-]?\d+(?:\.\d+)?)\s*%$", RegexOptions.Compiled);
        private static readonly Regex SummaryLabelRe = new Regex(@"^(?:合计|总计|小计|本页合计|累计|汇总|total|subtotal|grand\s*total)$", RegexOptions.Compiled | RegexOptions.IgnoreCase);
        private static readonly Regex IdHeaderHintRe = new Regex(@"(?:^id$|_id$|^no$|_no$|_code$|phone|mobile|tel|编号|单号|订单号|合同号|身份证|工号|手机|电话|编码|代码|流水号)", RegexOptions.Compiled | RegexOptions.IgnoreCase);
        private static readonly Regex DateHeaderHintRe = new Regex(@"(?:^date$|_date$|^month$|_month$|^year$|_year$|period|日期|年月|月份|季度|年份|期间)", RegexOptions.Compiled | RegexOptions.IgnoreCase);
        private static readonly Regex ScientificRe = new Regex(@"^[+-]?\d+(?:\.\d+)?[eE]\+\d+$", RegexOptions.Compiled);

        /// <summary>
        /// Builds a rich multi-hierarchy enterprise Sales & Comprehensive Budget dataset
        /// supporting Hierarchy Expand/Collapse (销售大区 -> 省份城市 -> 客户名称), Key & Text display,
        /// Prompts, Calculations, Comments, and Top-Down/Bottom-Up Planning!
        /// </summary>
        public static AnalysisDataset BuildEnterpriseSalesBudgetDataset()
        {
            AnalysisDataset ds = new AnalysisDataset();
            ds.DatasetId = "builtin_sales_budget_2026";
            ds.Name = "2026企业多维经营分析与全面预算模型";
            ds.SourceType = "BUILTIN";
            ds.Description = "内置企业级经营实绩与预算对比模型，含大区→城市→客户三级层次结构、产品线、期间及四项核心度量。";

            ds.Columns.Add(new DataColumnDef
            {
                Key = "region_code",
                DisplayName = "大区编码",
                Role = FieldSemanticRole.Identifier,
                SourceTableOrFile = "dw_enterprise_sales_budget",
                SourceColumnName = "region_code",
                SqlExpression = "fact.region_code",
                FormulaExpression = "原始业务大区代码 (R01~R04)",
                LogicDescription = "标识销售大区主数据编码，与【销售大区】配合支持 Key / Text 编码名称切换显示。"
            });
            ds.Columns.Add(new DataColumnDef
            {
                Key = "region",
                DisplayName = "销售大区",
                Role = FieldSemanticRole.Dimension,
                CodeColumnKey = "region_code",
                ChildHierarchyKey = "city",
                SourceTableOrFile = "dw_enterprise_sales_budget",
                SourceColumnName = "region_name",
                SqlExpression = "fact.region_name",
                FormulaExpression = "层级第1级：销售大区 ➔ 省份城市 ➔ 客户名称",
                LogicDescription = "三级组织层次根节点维度，支持在功能区【层次结构】中向下逐级展开下钻。"
            });
            ds.Columns.Add(new DataColumnDef
            {
                Key = "city",
                DisplayName = "省份城市",
                Role = FieldSemanticRole.Dimension,
                ParentHierarchyKey = "region",
                ChildHierarchyKey = "customer",
                SourceTableOrFile = "dw_enterprise_sales_budget",
                SourceColumnName = "city_name",
                SqlExpression = "fact.city_name",
                FormulaExpression = "层级第2级：隶属上级 [销售大区]",
                LogicDescription = "二级区域明细维度，下钻子级为【客户名称】。"
            });
            ds.Columns.Add(new DataColumnDef
            {
                Key = "customer",
                DisplayName = "客户名称",
                Role = FieldSemanticRole.Dimension,
                ParentHierarchyKey = "city",
                SourceTableOrFile = "dw_enterprise_sales_budget",
                SourceColumnName = "customer_name",
                SqlExpression = "fact.customer_name",
                FormulaExpression = "层级第3级（末级客户维度）",
                LogicDescription = "签约客户全称，用于明细账款核对及计划明细录入。"
            });
            ds.Columns.Add(new DataColumnDef
            {
                Key = "product_line",
                DisplayName = "产品线",
                Role = FieldSemanticRole.Dimension,
                SourceTableOrFile = "dw_enterprise_sales_budget",
                SourceColumnName = "product_line",
                SqlExpression = "fact.product_line",
                FormulaExpression = "产品条线归属分类",
                LogicDescription = "区分智能分析云平台、数据治理套件与实时数仓引擎三大产品线。"
            });
            ds.Columns.Add(new DataColumnDef
            {
                Key = "period_ym",
                DisplayName = "会计期间",
                Role = FieldSemanticRole.Dimension,
                IsDate = true,
                SourceTableOrFile = "dw_enterprise_sales_budget",
                SourceColumnName = "period_ym",
                SqlExpression = "DATE_FORMAT(fact.biz_date, '%Y-%m')",
                FormulaExpression = "=TEXT(biz_date, \"yyyy-mm\")",
                LogicDescription = "按自然月汇总的标准会计期间字段（格式 YYYY-MM），默认作为交叉表列维度横铺展示。"
            });
            ds.Columns.Add(new DataColumnDef
            {
                Key = "contract_id",
                DisplayName = "18位合同单号",
                Role = FieldSemanticRole.Identifier,
                GovernanceNote = "@文本保真",
                SourceTableOrFile = "dw_enterprise_sales_budget",
                SourceColumnName = "contract_id",
                SqlExpression = "CAST(fact.contract_id AS CHAR(18))",
                FormulaExpression = "文本格式 NumberFormat=\"@\"（防止长整数被 Excel 转为 E+17 截断）",
                LogicDescription = "18位长整数合同唯一编号，写入 Excel 时预先设为 @ 文本格式以保证末位数字不丢失精度。"
            });
            ds.Columns.Add(new DataColumnDef
            {
                Key = "actual_amt",
                DisplayName = "实际收入",
                Role = FieldSemanticRole.Measure,
                SourceTableOrFile = "dw_enterprise_sales_budget",
                SourceColumnName = "actual_amt",
                SqlExpression = "COALESCE(SUM(fact.actual_amt), 0)",
                FormulaExpression = "=SUM(实际收入明细) + 已保存计划调整 + 未保存计划分摊",
                LogicDescription = "企业当期确认营业收入实绩金额；在计划【更改】模式下支持改写明细或顶层总计反向按比例分摊。"
            });
            ds.Columns.Add(new DataColumnDef
            {
                Key = "budget_amt",
                DisplayName = "预算目标",
                Role = FieldSemanticRole.Measure,
                SourceTableOrFile = "dw_enterprise_sales_budget",
                SourceColumnName = "budget_amt",
                SqlExpression = "COALESCE(SUM(fact.budget_amt), 0)",
                FormulaExpression = "=SUM(全面预算目标口径) + 计划重算分摊增量",
                LogicDescription = "全面预算下达的考核目标值，可配合实际收入计算预实差额及完成偏差率。"
            });
            ds.Columns.Add(new DataColumnDef
            {
                Key = "collection_amt",
                DisplayName = "回款金额",
                Role = FieldSemanticRole.Measure,
                SourceTableOrFile = "dw_enterprise_sales_budget",
                SourceColumnName = "collection_amt",
                SqlExpression = "COALESCE(SUM(fact.collection_amt), 0)",
                FormulaExpression = "=SUM(核销到账回款明细)",
                LogicDescription = "客户实际到账核销回款额，可拖拽至【度量指标】分析资金回笼率。"
            });
            ds.Columns.Add(new DataColumnDef
            {
                Key = "qty",
                DisplayName = "签约套数",
                Role = FieldSemanticRole.Measure,
                SourceTableOrFile = "dw_enterprise_sales_budget",
                SourceColumnName = "qty",
                SqlExpression = "COALESCE(SUM(fact.qty), 0)",
                FormulaExpression = "=SUM(合同签约软件授权套数)",
                LogicDescription = "当期签约授权套数汇总指标。"
            });

            object[][] seed = new object[][]
            {
                new object[] { "R01", "华东大区", "上海", "上海远景智能集团", "智能分析云平台", "2026-01", "189202601000000101", 268000.0, 250000.0, 240000.0, 12.0 },
                new object[] { "R01", "华东大区", "上海", "上海远景智能集团", "数据治理套件", "2026-02", "189202602000000102", 185000.0, 180000.0, 185000.0, 8.0 },
                new object[] { "R01", "华东大区", "杭州", "浙江数联控股", "智能分析云平台", "2026-01", "189202601000000103", 196000.0, 200000.0, 170000.0, 9.0 },
                new object[] { "R01", "华东大区", "杭州", "浙江数联控股", "实时数仓引擎", "2026-03", "189202603000000104", 312000.0, 290000.0, 280000.0, 10.0 },
                new object[] { "R01", "华东大区", "苏州", "苏州精工智造", "数据治理套件", "2026-02", "189202602000000105", 142000.0, 150000.0, 142000.0, 6.0 },
                new object[] { "R02", "华南大区", "深圳", "深圳星瀚科技", "智能分析云平台", "2026-01", "189202601000000201", 320000.0, 300000.0, 310000.0, 15.0 },
                new object[] { "R02", "华南大区", "深圳", "深圳星瀚科技", "实时数仓引擎", "2026-02", "189202602000000202", 275000.0, 260000.0, 250000.0, 9.0 },
                new object[] { "R02", "华南大区", "广州", "广东粤通商贸", "数据治理套件", "2026-03", "189202603000000203", 168000.0, 175000.0, 160000.0, 7.0 },
                new object[] { "R03", "华北大区", "北京", "北京京华能源集团", "实时数仓引擎", "2026-01", "189202601000000301", 390000.0, 360000.0, 350000.0, 14.0 },
                new object[] { "R03", "华北大区", "北京", "北京京华能源集团", "智能分析云平台", "2026-02", "189202602000000302", 224000.0, 230000.0, 210000.0, 10.0 },
                new object[] { "R03", "华北大区", "天津", "天津海河港口科技", "数据治理套件", "2026-03", "189202603000000303", 156000.0, 150000.0, 156000.0, 6.0 },
                new object[] { "R04", "西南大区", "成都", "成都天府数字科创", "智能分析云平台", "2026-01", "189202601000000401", 148000.0, 140000.0, 140000.0, 7.0 },
                new object[] { "R04", "西南大区", "重庆", "重庆山城汽车工业", "实时数仓引擎", "2026-03", "189202603000000402", 215000.0, 200000.0, 195000.0, 8.0 }
            };

            string[] keys = new string[] { "region_code", "region", "city", "customer", "product_line", "period_ym", "contract_id", "actual_amt", "budget_amt", "collection_amt", "qty" };
            for (int r = 0; r < seed.Length; r++)
            {
                Dictionary<string, object> rec = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
                for (int c = 0; c < keys.Length; c++)
                {
                    rec[keys[c]] = seed[r][c];
                }
                ds.Rows.Add(rec);
            }
            ds.GovernanceLogs.Add("已加载内置三级层次结构经营与全面预算数据集（13 条聚合基准事实，支持下钻、预算回写与变体筛选）。");
            return ds;
        }

        /// <summary>
        /// Populates a realistic messy local Excel ledger sheet inside Excel so users can see raw messy data
        /// (merged banner, merged region cells, ¥ currency, accounting negative, 18-digit order IDs, manual 合计 row)
        /// and govern it directly inside Excel!
        /// </summary>
        public static Excel.Worksheet CreateDemoMessyRawSheetInWorkbook(Excel.Workbook wb)
        {
            string baseName = "原始待清洗台账";
            Excel.Worksheet target = null;
            foreach (Excel.Worksheet ws in wb.Worksheets)
            {
                if (string.Equals(ws.Name, baseName, StringComparison.OrdinalIgnoreCase))
                {
                    target = ws;
                    break;
                }
            }
            if (target == null)
            {
                target = (Excel.Worksheet)wb.Worksheets.Add(Type.Missing, wb.Worksheets[wb.Worksheets.Count], Type.Missing, Type.Missing);
                target.Name = baseName;
            }
            else
            {
                target.Cells.Clear();
            }

            // Row 1: Merged report title banner A1:G1
            Excel.Range banner = target.Range["A1:G1"];
            banner.Merge(false);
            banner.Value2 = "2026年第一季度线下渠道手工报销与销售台账（含合并格与手工合计）";
            banner.Font.Bold = true;
            banner.Font.Size = 13;
            banner.HorizontalAlignment = Excel.XlHAlign.xlHAlignCenter;
            banner.Interior.Color = ColorTranslator.ToOle(Color.FromArgb(219, 234, 254));

            string[] hdrs = new string[] { "业务大区", "18位流水单号", "客户名称", "签约日期", "产品类别", "签约数量", "含税金额" };
            for (int c = 0; c < hdrs.Length; c++)
            {
                Excel.Range hc = (Excel.Range)target.Cells[2, c + 1];
                hc.Value2 = hdrs[c];
                hc.Font.Bold = true;
                hc.Interior.Color = ColorTranslator.ToOle(Color.FromArgb(241, 245, 249));
            }

            object[,] rawRows = new object[,]
            {
                { "华东", "'189000000000000801", "上海云智科技", "2026年1月15日", "分析平台", 12, "¥158,000.50" },
                { "",     "'189000000000000802", "杭州数联集团", "2026/02/11",   "数据治理", 8,  "¥112,400.00" },
                { "",     "'189000000000000803", "上海云智科技", "2026-03-06",   "分析平台", -1, "(12,000.00)" },
                { "华南", "'189000000000000804", "深圳星瀚科技", "2026年1月22日", "实时数仓", 15, "¥216,000.00" },
                { "",     "'189000000000000805", "广州粤通物流", "2026年2月19日", "数据治理", 6,  "¥84,600.00" },
                { "华北", "'189000000000000806", "北京京华能源", "2026/01/28",   "实时数仓", 20, "¥285,000.00" },
                { "",     "'189000000000000807", "天津海河智造", "2026年3月14日", "分析平台", 9,  "¥117,500.00" },
                { "合计", "",                   "",             "",             "",         69, "¥961,500.50" }
            };

            Excel.Range bodyRange = target.Range["A3:G10"];
            bodyRange.Value2 = rawRows;

            // Merge region blocks A3:A5, A6:A7, A8:A9 just like messy Chinese finance spreadsheets!
            Excel.Application app = wb.Application;
            bool prevAlerts = app.DisplayAlerts;
            app.DisplayAlerts = false;
            try
            {
                target.Range["A3:A5"].Merge(false);
                target.Range["A6:A7"].Merge(false);
                target.Range["A8:A9"].Merge(false);
            }
            finally
            {
                app.DisplayAlerts = prevAlerts;
            }

            target.Range["A2:G10"].Borders.LineStyle = Excel.XlLineStyle.xlContinuous;
            target.Columns.AutoFit();
            return target;
        }

        /// <summary>
        /// Reads and cleans an Excel Range directly inside Excel (expanding MergeArea cells, skipping top banner,
        /// stripping manual 合计 rows, parsing ¥ currencies & accounting negatives, normalizing dates & deriving YYYY-MM).
        /// </summary>
        public static AnalysisDataset AnalyzeAndCleanExcelRange(
            Excel.Range sourceRange,
            string sourceTitle,
            LocalExcelCleanConfig cfg
        )
        {
            if (cfg == null) cfg = new LocalExcelCleanConfig();
            int rowCount = sourceRange.Rows.Count;
            int colCount = sourceRange.Columns.Count;
            if (rowCount < 2 || colCount < 1)
            {
                throw new InvalidOperationException("所选工作表区域行数不足（至少需要表头行与 1 行数据）。");
            }

            string[,] rawGrid = new string[rowCount, colCount];
            object rawValues = sourceRange.Value2;
            object rawTexts = sourceRange.Text;

            if (rowCount == 1 && colCount == 1)
            {
                rawGrid[0, 0] = rawValues != null ? Convert.ToString(rawValues) : "";
            }
            else
            {
                object[,] valArr = rawValues as object[,];
                object[,] txtArr = rawTexts as object[,];
                for (int r = 1; r <= rowCount; r++)
                {
                    for (int c = 1; c <= colCount; c++)
                    {
                        object v = valArr != null ? valArr[r, c] : null;
                        string t = (txtArr != null && txtArr[r, c] != null) ? Convert.ToString(txtArr[r, c]).Trim() : "";
                        if (v == null || Convert.ToString(v).Trim().Length == 0)
                        {
                            rawGrid[r - 1, c - 1] = t;
                        }
                        else if (v is double && t.Length > 0 && (t.IndexOf('年') >= 0 || t.IndexOf('-') >= 0 || t.IndexOf('/') >= 0 || t.IndexOf('¥') >= 0 || t.IndexOf('￥') >= 0 || t.IndexOf('%') >= 0))
                        {
                            rawGrid[r - 1, c - 1] = t;
                        }
                        else
                        {
                            rawGrid[r - 1, c - 1] = Convert.ToString(v).Trim();
                        }
                    }
                }
            }

            int expandedMerges = 0;
            string skippedBanner = null;

            // Detect merged cells inside sourceRange
            object hasMergesObj = sourceRange.MergeCells;
            bool anyMerges = hasMergesObj == null /* DBNull when mixed merges! */ || (hasMergesObj is bool && (bool)hasMergesObj);
            if (anyMerges && cfg.ExpandMergedCells)
            {
                int baseRow = sourceRange.Row;
                int baseCol = sourceRange.Column;
                HashSet<string> visitedMergeAddrs = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

                for (int r = 1; r <= Math.Min(rowCount, 500); r++)
                {
                    for (int c = 1; c <= colCount; c++)
                    {
                        Excel.Range cell = (Excel.Range)sourceRange.Cells[r, c];
                        if ((bool)cell.MergeCells)
                        {
                            Excel.Range ma = cell.MergeArea;
                            string maAddr = ma.Address;
                            if (visitedMergeAddrs.Contains(maAddr)) continue;
                            visitedMergeAddrs.Add(maAddr);

                            int rStart = ma.Row - baseRow;
                            int cStart = ma.Column - baseCol;
                            int rEnd = rStart + ma.Rows.Count - 1;
                            int cEnd = cStart + ma.Columns.Count - 1;

                            if (rStart == 0 && rEnd == 0 && (cEnd - cStart + 1) >= Math.Max(2, colCount / 2))
                            {
                                skippedBanner = (rStart >= 0 && cStart >= 0) ? rawGrid[rStart, cStart] : null;
                                continue;
                            }

                            string topVal = (rStart >= 0 && rStart < rowCount && cStart >= 0 && cStart < colCount)
                                ? rawGrid[rStart, cStart]
                                : "";
                            if (!string.IsNullOrEmpty(topVal))
                            {
                                for (int rr = Math.Max(0, rStart); rr <= Math.Min(rowCount - 1, rEnd); rr++)
                                {
                                    for (int cc = Math.Max(0, cStart); cc <= Math.Min(colCount - 1, cEnd); cc++)
                                    {
                                        if (rr == rStart && cc == cStart) continue;
                                        if (string.IsNullOrEmpty(rawGrid[rr, cc]))
                                        {
                                            rawGrid[rr, cc] = topVal;
                                            expandedMerges++;
                                        }
                                    }
                                }
                            }
                        }
                    }
                }
            }

            AnalysisDataset resultDs = CleanRawStringMatrix(rawGrid, sourceTitle, cfg, expandedMerges, skippedBanner);
            try
            {
                if (sourceRange != null && sourceRange.Worksheet != null)
                {
                    resultDs.OriginSourceSheetName = sourceRange.Worksheet.Name;
                }
            }
            catch { }
            return resultDs;
        }

        public static List<string> ListExcelFileSheets(Excel.Application app, string filePath)
        {
            List<string> sheets = new List<string>();
            if (app == null) throw new InvalidOperationException("Excel 实例未就绪。");
            bool prevAlerts = app.DisplayAlerts;
            bool prevUpdating = app.ScreenUpdating;
            MsoAutomationSecurity prevSec = app.AutomationSecurity;
            app.DisplayAlerts = false;
            app.ScreenUpdating = false;
            app.AutomationSecurity = MsoAutomationSecurity.msoAutomationSecurityForceDisable;
            Excel.Workbook tempWb = null;
            try
            {
                tempWb = app.Workbooks.Open(
                    filePath, 0, true, Type.Missing, Type.Missing, Type.Missing,
                    true, Type.Missing, Type.Missing, false, false, Type.Missing, false, Type.Missing, Type.Missing
                );
                foreach (Excel.Worksheet ws in tempWb.Worksheets)
                {
                    sheets.Add(ws.Name);
                }
            }
            finally
            {
                if (tempWb != null)
                {
                    try { tempWb.Close(false, Type.Missing, Type.Missing); } catch { }
                    try { System.Runtime.InteropServices.Marshal.ReleaseComObject(tempWb); } catch { }
                }
                app.AutomationSecurity = prevSec;
                app.DisplayAlerts = prevAlerts;
                app.ScreenUpdating = prevUpdating;
            }
            return sheets;
        }

        internal static string FindSqliteCliPath()
        {
            string[] candidates = new string[]
            {
                @"C:\Android\android-sdk\platform-tools\sqlite3.exe",
                @"C:\sqlite\sqlite3.exe",
                @"C:\Program Files\SQLite\sqlite3.exe"
            };
            for (int i = 0; i < candidates.Length; i++)
            {
                if (File.Exists(candidates[i])) return candidates[i];
            }
            try
            {
                string pathEnv = Environment.GetEnvironmentVariable("PATH") ?? "";
                string[] dirs = pathEnv.Split(';');
                for (int i = 0; i < dirs.Length; i++)
                {
                    string d = (dirs[i] ?? "").Trim();
                    if (d.Length == 0) continue;
                    string cand = Path.Combine(d, "sqlite3.exe");
                    if (File.Exists(cand)) return cand;
                }
            }
            catch { }
            return null;
        }

        internal static string FindPythonExePath()
        {
            string[] candidates = new string[]
            {
                @"C:\Python314\python.exe",
                @"C:\Python313\python.exe",
                @"C:\Python312\python.exe",
                @"C:\Python311\python.exe"
            };
            for (int i = 0; i < candidates.Length; i++)
            {
                if (File.Exists(candidates[i])) return candidates[i];
            }
            try
            {
                string pathEnv = Environment.GetEnvironmentVariable("PATH") ?? "";
                string[] dirs = pathEnv.Split(';');
                for (int i = 0; i < dirs.Length; i++)
                {
                    string d = (dirs[i] ?? "").Trim();
                    if (d.Length == 0) continue;
                    string cand = Path.Combine(d, "python.exe");
                    if (File.Exists(cand)) return cand;
                }
            }
            catch { }
            return null;
        }

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern uint GetShortPathName(string lpszLongPath, StringBuilder lpszShortPath, uint cchBuffer);

        private static bool IsPureAscii(string s)
        {
            if (string.IsNullOrEmpty(s)) return true;
            for (int i = 0; i < s.Length; i++)
            {
                if (s[i] > 127) return false;
            }
            return true;
        }

        /// <summary>
        /// Ensures external sqlite3.exe (which often uses legacy ANSI argv on Windows)
        /// receives an ASCII-safe path via Win32 short path or a temporary staged copy.
        /// </summary>
        internal static string PrepareCliReadableSqlitePath(string dbPath, out string cleanupTempBase)
        {
            cleanupTempBase = null;
            if (string.IsNullOrEmpty(dbPath) || IsPureAscii(dbPath)) return dbPath;

            try
            {
                StringBuilder sb = new StringBuilder(520);
                uint n = GetShortPathName(dbPath, sb, (uint)sb.Capacity);
                if (n > 0 && n < sb.Capacity)
                {
                    string shortPath = sb.ToString();
                    if (IsPureAscii(shortPath) && File.Exists(shortPath)) return shortPath;
                }
            }
            catch { }

            string tmpBase = Path.Combine(Path.GetTempPath(), "dp_sqstage_" + Guid.NewGuid().ToString("N").Substring(0, 8) + ".sqlite");
            File.Copy(dbPath, tmpBase, true);
            try { if (File.Exists(dbPath + "-wal")) File.Copy(dbPath + "-wal", tmpBase + "-wal", true); } catch { }
            try { if (File.Exists(dbPath + "-shm")) File.Copy(dbPath + "-shm", tmpBase + "-shm", true); } catch { }
            cleanupTempBase = tmpBase;
            return tmpBase;
        }

        internal static void CleanupTempSqlitePath(string cleanupTempBase)
        {
            if (string.IsNullOrEmpty(cleanupTempBase)) return;
            try { if (File.Exists(cleanupTempBase)) File.Delete(cleanupTempBase); } catch { }
            try { if (File.Exists(cleanupTempBase + "-wal")) File.Delete(cleanupTempBase + "-wal"); } catch { }
            try { if (File.Exists(cleanupTempBase + "-shm")) File.Delete(cleanupTempBase + "-shm"); } catch { }
        }

        internal static string RunSqliteToCsv(string dbPath, string sqlText, bool includeHeaders)
        {
            if (string.IsNullOrEmpty(dbPath) || !File.Exists(dbPath))
                throw new FileNotFoundException("SQLite 数据库文件不存在。", dbPath);

            string cli = FindSqliteCliPath();
            if (!string.IsNullOrEmpty(cli))
            {
                string cleanupTemp;
                string safeDbPath = PrepareCliReadableSqlitePath(dbPath, out cleanupTemp);
                try
                {
                    ProcessStartInfo psi = new ProcessStartInfo();
                    psi.FileName = cli;
                    psi.Arguments = string.Format("-csv {0} \"{1}\"", includeHeaders ? "-header" : "-noheader", safeDbPath.Replace("\"", ""));
                    psi.UseShellExecute = false;
                    psi.CreateNoWindow = true;
                    psi.RedirectStandardInput = true;
                    psi.RedirectStandardOutput = true;
                    psi.RedirectStandardError = true;
                    psi.StandardOutputEncoding = Encoding.UTF8;
                    psi.StandardErrorEncoding = Encoding.UTF8;

                    using (Process p = Process.Start(psi))
                    {
                        using (StreamWriter sw = new StreamWriter(p.StandardInput.BaseStream, new UTF8Encoding(false)))
                        {
                            sw.WriteLine(sqlText);
                        }
                        StringBuilder errSb = new StringBuilder();
                        System.Threading.Thread tErr = new System.Threading.Thread(delegate()
                        {
                            try { errSb.Append(p.StandardError.ReadToEnd()); } catch { }
                        });
                        tErr.IsBackground = true;
                        tErr.Start();
                        string stdout = p.StandardOutput.ReadToEnd();
                        bool ok = p.WaitForExit(15000);
                        tErr.Join(1000);
                        if (!ok) { try { p.Kill(); } catch { } throw new TimeoutException("SQLite 查询超时。"); }
                        if (p.ExitCode != 0)
                        {
                            throw new InvalidOperationException("sqlite3.exe 错误：" + errSb.ToString().Trim());
                        }
                        return stdout;
                    }
                }
                finally
                {
                    CleanupTempSqlitePath(cleanupTemp);
                }
            }

            string py = FindPythonExePath();
            if (!string.IsNullOrEmpty(py))
            {
                string pyOneLiner = "import sqlite3,sys,csv;con=sqlite3.connect('file:'+sys.argv[1]+'?mode=ro',uri=True);cur=con.cursor();cur.execute(sys.argv[2]);w=csv.writer(sys.stdout,lineterminator='\\n');(w.writerow([d[0] for d in cur.description]) if sys.argv[3]=='1' and cur.description else None);[w.writerow(['' if v is None else str(v) for v in r]) for r in cur.fetchall()]";
                ProcessStartInfo psi = new ProcessStartInfo();
                psi.FileName = py;
                psi.Arguments = string.Format("-X utf8 -c \"{0}\" \"{1}\" \"{2}\" {3}",
                    pyOneLiner.Replace("\"", "\\\""),
                    dbPath.Replace("\"", ""),
                    sqlText.Replace("\"", "\\\""),
                    includeHeaders ? "1" : "0");
                psi.UseShellExecute = false;
                psi.CreateNoWindow = true;
                psi.RedirectStandardOutput = true;
                psi.RedirectStandardError = true;
                psi.StandardOutputEncoding = Encoding.UTF8;
                psi.StandardErrorEncoding = Encoding.UTF8;
                using (Process p = Process.Start(psi))
                {
                    StringBuilder errSb = new StringBuilder();
                    System.Threading.Thread tErr = new System.Threading.Thread(delegate()
                    {
                        try { errSb.Append(p.StandardError.ReadToEnd()); } catch { }
                    });
                    tErr.IsBackground = true;
                    tErr.Start();
                    string stdout = p.StandardOutput.ReadToEnd();
                    bool ok = p.WaitForExit(15000);
                    tErr.Join(1000);
                    if (!ok) { try { p.Kill(); } catch { } throw new TimeoutException("Python SQLite 查询超时。"); }
                    if (p.ExitCode != 0) throw new InvalidOperationException("Python sqlite3 错误：" + errSb.ToString().Trim());
                    return stdout;
                }
            }

            throw new InvalidOperationException("未检测到本机 sqlite3.exe 或 Python sqlite3 运行环境。");
        }

        public static List<string> ListSqliteTables(string dbPath)
        {
            string csv = RunSqliteToCsv(dbPath, "SELECT name FROM sqlite_master WHERE type IN ('table','view') AND name NOT LIKE 'sqlite_%' ORDER BY name;", false);
            string[,] grid = ParseDelimitedTextToGrid(csv, ',');
            List<string> list = new List<string>();
            for (int r = 0; r < grid.GetLength(0); r++)
            {
                string n = (grid[r, 0] ?? "").Trim();
                if (!string.IsNullOrEmpty(n)) list.Add(n);
            }
            return list;
        }

        public static AnalysisDataset LoadSqliteTable(string dbPath, string tableName)
        {
            List<string> tbls = ListSqliteTables(dbPath);
            if (tbls.Count == 0)
                throw new InvalidOperationException("SQLite 数据库中未发现用户表或视图。");

            string targetTbl = tbls[0];
            if (!string.IsNullOrEmpty(tableName))
            {
                string match = null;
                for (int i = 0; i < tbls.Count; i++)
                {
                    if (string.Equals(tbls[i], tableName.Trim(), StringComparison.OrdinalIgnoreCase))
                    {
                        match = tbls[i];
                        break;
                    }
                }
                if (match == null) throw new InvalidOperationException("SQLite 中不存在表或视图 [" + tableName + "]。");
                targetTbl = match;
            }

            string qIdent = "\"" + targetTbl.Replace("\"", "\"\"") + "\"";
            string dataCsv = RunSqliteToCsv(dbPath, string.Format("SELECT * FROM {0} LIMIT 50001;", qIdent), true);
            string[,] rawGrid = ParseDelimitedTextToGrid(dataCsv, ',');
            int rawRows = rawGrid.GetLength(0);
            bool truncated = rawRows > 50001;
            if (truncated)
            {
                int cols = rawGrid.GetLength(1);
                string[,] trimmed = new string[50001, cols];
                for (int r = 0; r < 50001; r++)
                    for (int c = 0; c < cols; c++)
                        trimmed[r, c] = rawGrid[r, c];
                rawGrid = trimmed;
            }

            AnalysisDataset ds = CleanRawStringMatrix(rawGrid, Path.GetFileNameWithoutExtension(dbPath) + "." + targetTbl, new LocalExcelCleanConfig(), 0, null);
            ds.DatasetId = "sqlite_" + Math.Abs((dbPath + "::" + targetTbl).GetHashCode()).ToString(CultureInfo.InvariantCulture);
            ds.Name = "[SQLite] " + Path.GetFileName(dbPath) + " · " + targetTbl;
            ds.SourceType = "SQLITE";
            ds.SourceFilePath = dbPath;
            ds.SqliteTableName = targetTbl;
            ds.OriginSourceSheetName = null;
            ds.IsTruncated = truncated;
            ds.SourceRowLimit = truncated ? 50000 : 0;
            ds.TruncatedMessage = truncated ? "SQLite 数据超过 50,000 行，已截断载入前 50,000 行。" : "";
            for (int c = 0; c < ds.Columns.Count; c++)
            {
                ds.Columns[c].SourceTableOrFile = targetTbl;
            }
            ds.GovernanceLogs.Add(string.Format("已原生连接 SQLite [{0}] 表 `{1}`，载入 {2} 行 × {3} 列。", Path.GetFileName(dbPath), targetTbl, ds.Rows.Count, ds.Columns.Count));
            return ds;
        }

        public static AnalysisDataset ImportExternalTableFile(Excel.Application app, string filePath, LocalExcelCleanConfig cfg)
        {
            return ImportExternalTableFile(app, filePath, null, cfg);
        }

        public static AnalysisDataset ImportExternalTableFile(Excel.Application app, string filePath, string sheetOrTableName, LocalExcelCleanConfig cfg)
        {
            string ext = (Path.GetExtension(filePath) ?? "").ToLowerInvariant();
            if (ext == ".sqlite" || ext == ".sqlite3" || ext == ".db")
            {
                return LoadSqliteTable(filePath, sheetOrTableName);
            }
            if (ext == ".xlsx" || ext == ".xls" || ext == ".xlsm")
            {
                if (app == null) throw new InvalidOperationException("Excel 实例未就绪。");
                bool prevAlerts = app.DisplayAlerts;
                bool prevUpdating = app.ScreenUpdating;
                MsoAutomationSecurity prevSec = app.AutomationSecurity;
                app.DisplayAlerts = false;
                app.ScreenUpdating = false;
                app.AutomationSecurity = MsoAutomationSecurity.msoAutomationSecurityForceDisable;
                Excel.Workbook tempWb = null;
                try
                {
                    tempWb = app.Workbooks.Open(
                        filePath, 0, true, Type.Missing, Type.Missing, Type.Missing,
                        true, Type.Missing, Type.Missing, false, false, Type.Missing, false, Type.Missing, Type.Missing
                    );
                    Excel.Worksheet targetWs = null;
                    if (!string.IsNullOrEmpty(sheetOrTableName))
                    {
                        foreach (Excel.Worksheet s in tempWb.Worksheets)
                        {
                            if (string.Equals(s.Name, sheetOrTableName.Trim(), StringComparison.OrdinalIgnoreCase))
                            {
                                targetWs = s;
                                break;
                            }
                        }
                    }
                    if (targetWs == null) targetWs = (Excel.Worksheet)tempWb.Worksheets[1];

                    AnalysisDataset extDs = AnalyzeAndCleanExcelRange(targetWs.UsedRange, Path.GetFileNameWithoutExtension(filePath) + "_" + targetWs.Name, cfg);
                    extDs.OriginSourceSheetName = null; // External closed file, not an active workbook tab
                    extDs.SourceFilePath = filePath;
                    extDs.SourceSheetName = targetWs.Name;
                    return extDs;
                }
                finally
                {
                    if (tempWb != null)
                    {
                        try { tempWb.Close(false, Type.Missing, Type.Missing); } catch { }
                        try { System.Runtime.InteropServices.Marshal.ReleaseComObject(tempWb); } catch { }
                    }
                    app.AutomationSecurity = prevSec;
                    app.DisplayAlerts = prevAlerts;
                    app.ScreenUpdating = prevUpdating;
                }
            }
            AnalysisDataset csvDs = CleanDelimitedFile(filePath, cfg);
            csvDs.SourceFilePath = filePath;
            return csvDs;
        }

        public static AnalysisDataset CleanDelimitedFile(string filePath, LocalExcelCleanConfig cfg)
        {
            byte[] bytes;
            using (FileStream fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            {
                if (fs.Length > 80L * 1024 * 1024)
                {
                    throw new InvalidOperationException("文件体积超过 80MB 上限，建议先导入 SQLite/MySQL 后按条件分析。");
                }
                using (MemoryStream ms = new MemoryStream())
                {
                    fs.CopyTo(ms);
                    bytes = ms.ToArray();
                }
            }

            string content;
            if (bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF)
            {
                content = Encoding.UTF8.GetString(bytes, 3, bytes.Length - 3);
            }
            else if (bytes.Length >= 2 && bytes[0] == 0xFF && bytes[1] == 0xFE)
            {
                content = Encoding.Unicode.GetString(bytes, 2, bytes.Length - 2);
            }
            else
            {
                try
                {
                    UTF8Encoding strictUtf8 = new UTF8Encoding(false, true);
                    content = strictUtf8.GetString(bytes);
                }
                catch
                {
                    content = Encoding.GetEncoding(936).GetString(bytes); // GBK Chinese Excel CSV!
                }
            }

            string[,] grid = ParseDelimitedTextToGrid(content, null);
            return CleanRawStringMatrix(grid, Path.GetFileName(filePath), cfg ?? new LocalExcelCleanConfig(), 0, null);
        }

        internal static string[,] ParseDelimitedTextToGrid(string content, char? forcedDelimiter)
        {
            if (string.IsNullOrEmpty(content)) return new string[0, 1];

            char delim;
            if (forcedDelimiter.HasValue)
            {
                delim = forcedDelimiter.Value;
            }
            else
            {
                string sampleHead = content.Length > 4096 ? content.Substring(0, 4096) : content;
                int tabCnt = 0, commaCnt = 0, semiCnt = 0;
                bool qState = false;
                for (int i = 0; i < sampleHead.Length; i++)
                {
                    char ch = sampleHead[i];
                    if (ch == '"') qState = !qState;
                    else if (!qState)
                    {
                        if (ch == '\t') tabCnt++;
                        else if (ch == ',') commaCnt++;
                        else if (ch == ';') semiCnt++;
                    }
                }
                delim = (tabCnt >= commaCnt && tabCnt > 0) ? '\t' : (semiCnt > commaCnt ? ';' : ',');
            }

            List<List<string>> parsedRows = new List<List<string>>();
            List<string> curRow = new List<string>();
            StringBuilder curCell = new StringBuilder();
            bool inQuotes = false;
            int maxCols = 0;

            for (int i = 0; i < content.Length; i++)
            {
                char ch = content[i];
                if (inQuotes)
                {
                    if (ch == '"')
                    {
                        if (i + 1 < content.Length && content[i + 1] == '"')
                        {
                            curCell.Append('"');
                            i++;
                        }
                        else
                        {
                            inQuotes = false;
                        }
                    }
                    else
                    {
                        curCell.Append(ch);
                    }
                }
                else if (ch == '"')
                {
                    inQuotes = true;
                }
                else if (ch == delim)
                {
                    curRow.Add(FinalizeCsvToken(curCell.ToString()));
                    curCell.Length = 0;
                }
                else if (ch == '\r' || ch == '\n')
                {
                    if (ch == '\r' && i + 1 < content.Length && content[i + 1] == '\n') i++;
                    curRow.Add(FinalizeCsvToken(curCell.ToString()));
                    curCell.Length = 0;
                    bool anyNonEmpty = false;
                    for (int k = 0; k < curRow.Count; k++)
                    {
                        if (curRow[k].Length > 0) { anyNonEmpty = true; break; }
                    }
                    if (anyNonEmpty)
                    {
                        if (curRow.Count > maxCols) maxCols = curRow.Count;
                        parsedRows.Add(curRow);
                    }
                    curRow = new List<string>();
                }
                else
                {
                    curCell.Append(ch);
                }
            }
            if (curCell.Length > 0 || curRow.Count > 0)
            {
                curRow.Add(FinalizeCsvToken(curCell.ToString()));
                bool anyNonEmpty = false;
                for (int k = 0; k < curRow.Count; k++)
                {
                    if (curRow[k].Length > 0) { anyNonEmpty = true; break; }
                }
                if (anyNonEmpty)
                {
                    if (curRow.Count > maxCols) maxCols = curRow.Count;
                    parsedRows.Add(curRow);
                }
            }

            string[,] grid = new string[parsedRows.Count, Math.Max(1, maxCols)];
            for (int r = 0; r < parsedRows.Count; r++)
            {
                List<string> rowList = parsedRows[r];
                for (int c = 0; c < maxCols; c++)
                {
                    grid[r, c] = c < rowList.Count ? rowList[c] : "";
                }
            }
            return grid;
        }

        private static string FinalizeCsvToken(string raw)
        {
            string s = (raw ?? "").Trim();
            // Unwrap ="189000..." Excel CSV text-literal formula wrapper if present
            if (s.StartsWith("=\"") && s.EndsWith("\"") && s.Length >= 3)
            {
                s = s.Substring(2, s.Length - 3);
            }
            return s.TrimStart('\'');
        }

        public static AnalysisDataset CleanRawStringMatrix(
            string[,] rawGrid,
            string sourceTitle,
            LocalExcelCleanConfig cfg,
            int preExpandedMerges,
            string preDetectedBanner
        )
        {
            int totalRows = rawGrid.GetLength(0);
            int totalCols = rawGrid.GetLength(1);
            string banner = preDetectedBanner;

            // 1. Detect header row (0-based)
            int headerIdx = 0;
            if (cfg.ManualHeaderRow >= 1)
            {
                headerIdx = Math.Min(cfg.ManualHeaderRow - 1, totalRows - 1);
            }
            else
            {
                int bestScore = -1;
                for (int r = 0; r < Math.Min(totalRows, 6); r++)
                {
                    int nonEmpty = 0;
                    int textLabels = 0;
                    string singleText = null;
                    for (int c = 0; c < totalCols; c++)
                    {
                        string v = (rawGrid[r, c] ?? "").Trim();
                        if (v.Length > 0)
                        {
                            nonEmpty++;
                            singleText = v;
                            if (!PlainNumRe.IsMatch(v) && !CurrencyOrCommaRe.IsMatch(v)) textLabels++;
                        }
                    }
                    if (nonEmpty == 0) continue;
                    if (r == 0 && nonEmpty == 1 && totalCols >= 3)
                    {
                        if (string.IsNullOrEmpty(banner)) banner = singleText;
                        continue;
                    }
                    int score = nonEmpty * 2 + textLabels * 3;
                    if (score > bestScore)
                    {
                        bestScore = score;
                        headerIdx = r;
                        if (nonEmpty >= Math.Max(2, (totalCols * 3) / 5) && textLabels >= (nonEmpty * 3) / 5)
                            break;
                    }
                }
            }

            // 2. Collect body rows & strip manual 合计 / 小计 rows
            List<string[]> bodyRows = new List<string[]>();
            int strippedSummaryCount = 0;
            for (int r = headerIdx + 1; r < totalRows; r++)
            {
                string[] rowVals = new string[totalCols];
                bool anyVal = false;
                string firstNonEmpty = null;
                for (int c = 0; c < totalCols; c++)
                {
                    string v = (rawGrid[r, c] ?? "").Trim();
                    rowVals[c] = v;
                    if (v.Length > 0)
                    {
                        anyVal = true;
                        if (firstNonEmpty == null) firstNonEmpty = v;
                    }
                }
                if (!anyVal) continue;
                if (cfg.StripManualSummaryRows && firstNonEmpty != null && SummaryLabelRe.IsMatch(firstNonEmpty))
                {
                    strippedSummaryCount++;
                    continue;
                }
                bodyRows.Add(rowVals);
            }

            AnalysisDataset ds = new AnalysisDataset();
            ds.DatasetId = "local_" + Math.Abs(sourceTitle.GetHashCode()).ToString(CultureInfo.InvariantCulture);
            ds.Name = "[本地Excel] " + sourceTitle;
            ds.SourceType = "LOCAL_EXCEL";
            ds.Description = "经智能格式治理后的本地 Excel 数据集（来源：" + sourceTitle + "）";

            int cleanedCurrencies = 0;
            int normalizedDates = 0;
            int filledBlanks = 0;
            List<string> sciWarnings = new List<string>();

            List<int> activeCols = new List<int>();
            for (int c = 0; c < totalCols; c++)
            {
                string h = (rawGrid[headerIdx, c] ?? "").Trim();
                bool hasBody = false;
                for (int r = 0; r < bodyRows.Count; r++)
                {
                    if (bodyRows[r][c].Length > 0) { hasBody = true; break; }
                }
                if (h.Length > 0 || hasBody) activeCols.Add(c);
            }

            Dictionary<string, List<object>> colDataMap = new Dictionary<string, List<object>>(StringComparer.OrdinalIgnoreCase);
            HashSet<string> usedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            for (int idx = 0; idx < activeCols.Count; idx++)
            {
                int origCol = activeCols[idx];
                string rawHeader = (rawGrid[headerIdx, origCol] ?? "").Replace("\r", "").Replace("\n", " ").Trim();
                if (string.IsNullOrEmpty(rawHeader)) rawHeader = "列_" + (origCol + 1);
                string dispName = rawHeader;
                if (usedNames.Contains(dispName)) dispName = dispName + "_" + (idx + 1);
                usedNames.Add(dispName);
                string colKey = "c" + (idx + 1) + "_" + dispName;

                int nonNull = 0, numMatches = 0, dirtyNums = 0, pctMatches = 0, dateMatches = 0, idMatches = 0;
                for (int r = 0; r < bodyRows.Count; r++)
                {
                    string sv = bodyRows[r][origCol];
                    if (string.IsNullOrEmpty(sv)) continue;
                    nonNull++;
                    if (ScientificRe.IsMatch(sv) && !sciWarnings.Contains(dispName)) sciWarnings.Add(dispName);
                    if ((sv.StartsWith("0") && sv.Length > 1 && !sv.StartsWith("0.")) || Regex.IsMatch(sv, @"^\d{15,}$"))
                    {
                        idMatches++;
                        continue;
                    }
                    double dummyNum;
                    bool wasDirty, isPct;
                    if (TryParseExcelNumber(sv, out dummyNum, out wasDirty, out isPct))
                    {
                        numMatches++;
                        if (wasDirty) dirtyNums++;
                        if (isPct) pctMatches++;
                        continue;
                    }
                    string isoDate;
                    if (TryNormalizeDate(sv, out isoDate))
                    {
                        dateMatches++;
                    }
                }

                FieldSemanticRole role = FieldSemanticRole.Dimension;
                bool isDateCol = false;
                bool isPctCol = false;
                string note = "";

                if (nonNull > 0 && (idMatches > 0 || IdHeaderHintRe.IsMatch(dispName)))
                {
                    role = FieldSemanticRole.Identifier;
                    note = "@文本保真标识";
                }
                else if (nonNull > 0 && DateHeaderHintRe.IsMatch(dispName))
                {
                    role = FieldSemanticRole.Dimension;
                    isDateCol = (double)dateMatches / nonNull >= 0.5;
                    note = "时间/日期维度";
                }
                else if (nonNull > 0 && (double)numMatches / nonNull >= 0.8)
                {
                    role = FieldSemanticRole.Measure;
                    isPctCol = pctMatches > numMatches / 2;
                    if (dirtyNums > 0) note = "已洗货币/千分位";
                    else if (isPctCol) note = "百分比指标";
                }
                else if (nonNull > 0 && (double)dateMatches / nonNull >= 0.75)
                {
                    role = FieldSemanticRole.Dimension;
                    isDateCol = true;
                    note = "ISO标准日期";
                }

                FieldSemanticRole overrideRole;
                if (cfg.RoleOverrides != null && cfg.RoleOverrides.TryGetValue(colKey, out overrideRole))
                {
                    role = overrideRole;
                }
                else if (cfg.RoleOverrides != null && cfg.RoleOverrides.TryGetValue(dispName, out overrideRole))
                {
                    role = overrideRole;
                }

                List<object> values = new List<object>(bodyRows.Count);
                string prevText = null;
                for (int r = 0; r < bodyRows.Count; r++)
                {
                    string sv = bodyRows[r][origCol];
                    if (string.IsNullOrEmpty(sv))
                    {
                        if (cfg.FillDownBlankHierarchy && role != FieldSemanticRole.Measure && !string.IsNullOrEmpty(prevText))
                        {
                            filledBlanks++;
                            values.Add(prevText);
                        }
                        else
                        {
                            values.Add(role == FieldSemanticRole.Measure ? (object)0.0 : (object)"");
                        }
                        continue;
                    }

                    if (role == FieldSemanticRole.Measure)
                    {
                        double nv;
                        bool wd, ip;
                        if (TryParseExcelNumber(sv, out nv, out wd, out ip))
                        {
                            if (wd) cleanedCurrencies++;
                            values.Add(nv);
                        }
                        else
                        {
                            values.Add(0.0);
                        }
                    }
                    else
                    {
                        string cleanTxt = sv.TrimStart('\'');
                        if (isDateCol)
                        {
                            string iso;
                            if (TryNormalizeDate(cleanTxt, out iso))
                            {
                                if (iso != cleanTxt) normalizedDates++;
                                cleanTxt = iso;
                            }
                        }
                        prevText = cleanTxt;
                        values.Add(cleanTxt);
                    }
                }

                string localSqlExpr;
                string localFormulaExpr;
                string localLogicDesc;
                if (role == FieldSemanticRole.Identifier)
                {
                    localSqlExpr = string.Format("CAST([{0}] AS VARCHAR(64))", rawHeader);
                    localFormulaExpr = "文本保真清洗：剥离前导单引号 / =\"...\" 包装，强制设 Excel NumberFormat=\"@\"";
                    localLogicDesc = string.Format("来自本地数据第 {0} 列「{1}」，识别为长编码/单号标识，保留前导零与 18 位完整精度。", origCol + 1, rawHeader);
                }
                else if (role == FieldSemanticRole.Measure)
                {
                    if (isPctCol)
                    {
                        localSqlExpr = string.Format("COALESCE(AVG(TRY_CAST(REPLACE([{0}], '%', '') AS DECIMAL(18,4)) / 100.0), 0)", rawHeader);
                        localFormulaExpr = string.Format("=VALUE(SUBSTITUTE({0}, \"%\", \"\")) / 100（默认按 AVG 汇总防止百分比直接相加失真）", rawHeader);
                        localLogicDesc = string.Format("来自第 {0} 列「{1}」，识别为百分比度量，清洗时自动剥离 % 号并转为小数比例；已自动剔除原表手工合计行。", origCol + 1, rawHeader);
                    }
                    else if (dirtyNums > 0)
                    {
                        localSqlExpr = string.Format("COALESCE(SUM(CASE WHEN [{0}] LIKE '(%)' THEN -1 ELSE 1 END * CAST(REGEXP_REPLACE([{0}], '[¥￥$,() ]', '') AS DECIMAL(18,2))), 0)", rawHeader);
                        localFormulaExpr = string.Format("=清洗符号(¥/￥/千分位, 且会计括号 (x) 自动转负 -x) 后按 SUM/AVG 聚合", rawHeader);
                        localLogicDesc = string.Format("来自第 {0} 列「{1}」，自动清洗了 {2} 处货币符号/千分位/括号负数并剔除原表手工“合计/小计”行以防翻倍。", origCol + 1, rawHeader, dirtyNums);
                    }
                    else
                    {
                        localSqlExpr = string.Format("COALESCE(SUM(CAST([{0}] AS DECIMAL(18,2))), 0)", rawHeader);
                        localFormulaExpr = string.Format("=SUM(原表第 {0} 列 [{1}])", origCol + 1, rawHeader);
                        localLogicDesc = string.Format("来自第 {0} 列「{1}」，数值型度量字段（支持切换 SUM / AVG / COUNT / MAX / MIN 及自定义计算列）。", origCol + 1, rawHeader);
                    }
                }
                else if (isDateCol)
                {
                    localSqlExpr = string.Format("COALESCE(STR_TO_DATE([{0}], '%Y-%m-%d'), [{0}])", rawHeader);
                    localFormulaExpr = string.Format("=TEXT(DATEVALUE(清洗中文/斜杠/Excel序列号日期 [{0}]), \"yyyy-mm-dd\")", rawHeader);
                    localLogicDesc = string.Format("来自第 {0} 列「{1}」，已将“YYYY年M月D日 / YYYY/M/D / Excel数字日期”统一标准化为 ISO YYYY-MM-DD。", origCol + 1, rawHeader);
                }
                else
                {
                    localSqlExpr = string.Format("COALESCE(NULLIF(TRIM([{0}]), ''), <上方父级向下填充>)", rawHeader);
                    localFormulaExpr = (preExpandedMerges > 0 || filledBlanks > 0)
                        ? "MergeArea 合并单元格拆分 + 向下填充空白分组维度 (Fill-Down)"
                        : string.Format("原表第 {0} 列 [{1}] 去首尾空格标准化", origCol + 1, rawHeader);
                    localLogicDesc = string.Format("来自第 {0} 列「{1}」，分析分组维度字段；合并单元格与分组留空行已自动向下补全，确保透视聚合不丢行。", origCol + 1, rawHeader);
                }

                ds.Columns.Add(new DataColumnDef
                {
                    Key = colKey,
                    DisplayName = dispName,
                    Role = role,
                    IsDate = isDateCol,
                    IsPercent = isPctCol,
                    GovernanceNote = note,
                    SourceTableOrFile = sourceTitle,
                    SourceColumnName = rawHeader,
                    SqlExpression = localSqlExpr,
                    FormulaExpression = localFormulaExpr,
                    LogicDescription = localLogicDesc
                });
                colDataMap[colKey] = values;

                // Auto-derive YYYY-MM dimension column
                if (isDateCol && cfg.DeriveYearMonth)
                {
                    string ymKey = colKey + "_ym";
                    string ymName = dispName + "_年月";
                    List<object> ymVals = new List<object>(values.Count);
                    bool hasFullDate = false;
                    for (int r = 0; r < values.Count; r++)
                    {
                        string dv = Convert.ToString(values[r]);
                        if (dv != null && dv.Length >= 7 && Regex.IsMatch(dv, @"^\d{4}-\d{2}-\d{2}"))
                        {
                            hasFullDate = true;
                            ymVals.Add(dv.Substring(0, 7));
                        }
                        else
                        {
                            ymVals.Add(dv ?? "");
                        }
                    }
                    if (hasFullDate)
                    {
                        ds.Columns.Add(new DataColumnDef
                        {
                            Key = ymKey,
                            DisplayName = ymName,
                            Role = FieldSemanticRole.Dimension,
                            IsDate = true,
                            GovernanceNote = "衍生年月维",
                            SourceTableOrFile = sourceTitle + " (衍生计算字段)",
                            SourceColumnName = rawHeader,
                            SqlExpression = string.Format("DATE_FORMAT(STR_TO_DATE([{0}], '%Y-%m-%d'), '%Y-%m')", rawHeader),
                            FormulaExpression = string.Format("=TEXT([{0}], \"yyyy-mm\")  /* 截取 ISO 日期前 7 位 LEFT(d, 7) */", dispName),
                            LogicDescription = string.Format("由日期字段【{0}】经数据治理自动衍生生成的年月汇总维度，可直接作为交叉表列维度按月对比。", dispName)
                        });
                        colDataMap[ymKey] = ymVals;
                    }
                }
            }

            for (int r = 0; r < bodyRows.Count; r++)
            {
                Dictionary<string, object> rowDict = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
                for (int c = 0; c < ds.Columns.Count; c++)
                {
                    string k = ds.Columns[c].Key;
                    rowDict[k] = colDataMap[k][r];
                }
                ds.Rows.Add(rowDict);
            }

            if (!string.IsNullOrEmpty(banner))
                ds.GovernanceLogs.Add(string.Format("已自动跳过第 1 行合并标题横幅：「{0}」", banner));
            ds.GovernanceLogs.Add(string.Format("定位真实表头：第 {0} 行；有效数据记录：{1} 行（原始区域 {2} 行）", headerIdx + 1, ds.Rows.Count, totalRows));
            if (preExpandedMerges > 0)
                ds.GovernanceLogs.Add(string.Format("已自动拆分并填充合并单元格：{0} 处", preExpandedMerges));
            if (filledBlanks > 0)
                ds.GovernanceLogs.Add(string.Format("已向下填充留空分组层级：{0} 处", filledBlanks));
            if (strippedSummaryCount > 0)
                ds.GovernanceLogs.Add(string.Format("防重复汇总：已自动剔除末尾手工“合计/小计”行 {0} 行", strippedSummaryCount));
            if (cleanedCurrencies > 0)
                ds.GovernanceLogs.Add(string.Format("已将货币符号/千分位/会计括号负数转换为标准数值：{0} 处", cleanedCurrencies));
            if (normalizedDates > 0)
                ds.GovernanceLogs.Add(string.Format("已将中文/斜杠异构日期统一为 ISO 标准格式：{0} 处", normalizedDates));
            for (int w = 0; w < sciWarnings.Count; w++)
                ds.GovernanceLogs.Add(string.Format("【精度预警】列 [{0}] 含有科学计数法文本 (如 E+17)，建议原表设置文本格式避免精度截断。", sciWarnings[w]));

            return ds;
        }

        public static bool TryParseExcelNumber(string raw, out double num, out bool wasDirty, out bool isPercent)
        {
            num = 0;
            wasDirty = false;
            isPercent = false;
            if (string.IsNullOrEmpty(raw)) return false;
            string s = raw.Trim();

            Match pm = PercentRe.Match(s);
            if (pm.Success)
            {
                double p;
                if (double.TryParse(pm.Groups[1].Value, NumberStyles.Any, CultureInfo.InvariantCulture, out p))
                {
                    num = p / 100.0;
                    wasDirty = true;
                    isPercent = true;
                    return true;
                }
            }

            if (PlainNumRe.IsMatch(s))
            {
                string digits = s.TrimStart('+', '-');
                if (s.IndexOf('.') < 0 && digits.Length >= 15) return false;
                return double.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, out num);
            }

            if (CurrencyOrCommaRe.IsMatch(s))
            {
                bool neg = (s.IndexOf('(') >= 0 && s.IndexOf(')') >= 0) || (s.IndexOf('（') >= 0 && s.IndexOf('）') >= 0);
                string cleaned = Regex.Replace(s, @"(?:¥|￥|\$|€|£|RMB|USD|CNY|[()（），,\s])", "", RegexOptions.IgnoreCase);
                if (double.TryParse(cleaned, NumberStyles.Any, CultureInfo.InvariantCulture, out num))
                {
                    if (neg && num > 0) num = -num;
                    wasDirty = true;
                    return true;
                }
            }

            return false;
        }

        public static bool TryNormalizeDate(string raw, out string iso)
        {
            iso = null;
            if (string.IsNullOrEmpty(raw)) return false;
            string s = raw.Trim();

            // Excel numeric date serial (e.g. 46037)
            double serial;
            if (Regex.IsMatch(s, @"^\d{5}$") && double.TryParse(s, out serial) && serial >= 30000 && serial <= 65000)
            {
                DateTime dt = new DateTime(1899, 12, 30).AddDays(serial);
                iso = dt.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
                return true;
            }

            Match m1 = Regex.Match(s, @"^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})");
            if (m1.Success)
            {
                int y = int.Parse(m1.Groups[1].Value);
                int mo = int.Parse(m1.Groups[2].Value);
                int d = int.Parse(m1.Groups[3].Value);
                if (y >= 1970 && y <= 2100 && mo >= 1 && mo <= 12 && d >= 1 && d <= 31)
                {
                    iso = string.Format("{0:D4}-{1:D2}-{2:D2}", y, mo, d);
                    return true;
                }
            }

            Match m2 = Regex.Match(s, @"^(\d{4})年(\d{1,2})月(\d{1,2})日?$");
            if (m2.Success)
            {
                int y = int.Parse(m2.Groups[1].Value);
                int mo = int.Parse(m2.Groups[2].Value);
                int d = int.Parse(m2.Groups[3].Value);
                if (y >= 1970 && y <= 2100 && mo >= 1 && mo <= 12 && d >= 1 && d <= 31)
                {
                    iso = string.Format("{0:D4}-{1:D2}-{2:D2}", y, mo, d);
                    return true;
                }
            }

            return false;
        }

        /// <summary>
        /// Connects directly to MySQL (via native mysql.exe CLI first, falling back to local HTTPS gateway
        /// https://127.0.0.1:3401 only when CLI is unavailable) to list databases and tables/views.
        /// </summary>
        public static List<string> ConnectGatewayMysqlAndListObjects(
            string host,
            int port,
            string user,
            string password,
            out string defaultDb,
            out List<string> databases
        )
        {
            defaultDb = "";
            databases = new List<string>();

            string cleanHost = string.IsNullOrEmpty(host) ? "127.0.0.1" : host.Trim();
            int cleanPort = port > 0 ? port : 3306;
            string cleanUser = string.IsNullOrEmpty(user) ? "root" : user.Trim();

            if (!string.IsNullOrEmpty(GeminiExcelMysqlAgent.FindMysqlCliPath()))
            {
                AiLlmConfig tempCfg = new AiLlmConfig
                {
                    MysqlHost = cleanHost,
                    MysqlPort = cleanPort,
                    MysqlUser = cleanUser,
                    MysqlPassword = password ?? "",
                    MysqlDatabase = ""
                };
                MysqlTableResult dbRes = GeminiExcelMysqlAgent.ExecuteMysqlQuery(tempCfg, "", "SHOW DATABASES;");
                if (!dbRes.Ok)
                {
                    throw new InvalidOperationException("MySQL 直连登录失败：" + (dbRes.ErrorMessage ?? "请检查主机、端口与账号密码"));
                }

                HashSet<string> sysSchemas = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
                {
                    "information_schema", "mysql", "performance_schema", "sys"
                };
                for (int i = 0; i < dbRes.Rows.Count; i++)
                {
                    if (dbRes.Rows[i] != null && dbRes.Rows[i].Length > 0)
                    {
                        string dbName = (dbRes.Rows[i][0] ?? "").Trim();
                        if (dbName.Length > 0 && !sysSchemas.Contains(dbName))
                        {
                            databases.Add(dbName);
                        }
                    }
                }

                AiLlmConfig savedCfg = AiOfficeAndCrossSheetEngine.LoadLlmConfig();
                if (savedCfg != null && !string.IsNullOrEmpty(savedCfg.MysqlDatabase) && databases.Contains(savedCfg.MysqlDatabase))
                {
                    defaultDb = savedCfg.MysqlDatabase;
                }
                else if (databases.Count > 0)
                {
                    defaultDb = databases[0];
                }

                // Persist last working MySQL connection config so AI Agent & MySQL Dialog stay synchronized
                if (savedCfg != null)
                {
                    savedCfg.MysqlHost = cleanHost;
                    savedCfg.MysqlPort = cleanPort;
                    savedCfg.MysqlUser = cleanUser;
                    savedCfg.MysqlPassword = password ?? "";
                    if (!string.IsNullOrEmpty(defaultDb)) savedCfg.MysqlDatabase = defaultDb;
                    AiOfficeAndCrossSheetEngine.SaveLlmConfig(savedCfg);
                }

                if (!string.IsNullOrEmpty(defaultDb))
                {
                    return ListMysqlObjectsForDatabase(cleanHost, cleanPort, cleanUser, password, defaultDb);
                }
                return new List<string>();
            }

            return ConnectHttpGatewayMysqlAndListObjects(cleanHost, cleanPort, cleanUser, password, out defaultDb, out databases);
        }

        public static List<string> ListMysqlObjectsForDatabase(
            string host,
            int port,
            string user,
            string password,
            string database
        )
        {
            string cleanDb = SanitizeMysqlIdentifier(database);
            if (string.IsNullOrEmpty(cleanDb)) return new List<string>();

            if (!string.IsNullOrEmpty(GeminiExcelMysqlAgent.FindMysqlCliPath()))
            {
                AiLlmConfig tempCfg = new AiLlmConfig
                {
                    MysqlHost = string.IsNullOrEmpty(host) ? "127.0.0.1" : host.Trim(),
                    MysqlPort = port > 0 ? port : 3306,
                    MysqlUser = string.IsNullOrEmpty(user) ? "root" : user.Trim(),
                    MysqlPassword = password ?? "",
                    MysqlDatabase = cleanDb
                };
                string sql = string.Format(
                    "SELECT TABLE_NAME, TABLE_TYPE FROM INFORMATION_SCHEMA.TABLES WHERE TABLE_SCHEMA = '{0}' ORDER BY CASE WHEN TABLE_TYPE='BASE TABLE' THEN 0 ELSE 1 END, TABLE_NAME;",
                    cleanDb.Replace("'", "''")
                );
                MysqlTableResult objRes = GeminiExcelMysqlAgent.ExecuteMysqlQuery(tempCfg, cleanDb, sql);
                if (!objRes.Ok)
                {
                    throw new InvalidOperationException("读取数据库 [" + cleanDb + "] 表清单失败：" + objRes.ErrorMessage);
                }
                List<string> list = new List<string>();
                for (int i = 0; i < objRes.Rows.Count; i++)
                {
                    string[] r = objRes.Rows[i];
                    if (r == null || r.Length == 0) continue;
                    string name = (r[0] ?? "").Trim();
                    string ttype = r.Length > 1 ? (r[1] ?? "").Trim().ToUpperInvariant() : "BASE TABLE";
                    if (name.Length > 0)
                    {
                        list.Add((ttype.Contains("VIEW") ? "[视图] " : "[数据表] ") + name);
                    }
                }
                return list;
            }

            JavaScriptSerializer js = new JavaScriptSerializer();
            string csrf = FetchGatewayCsrf(js);
            string resp = PostGatewayJson(
                "https://127.0.0.1:3401/api/mysql/switch-db",
                js.Serialize(new Dictionary<string, object> { { "database", cleanDb } }),
                csrf
            );
            Dictionary<string, object> root = js.Deserialize<Dictionary<string, object>>(resp);
            List<string> objs = new List<string>();
            Dictionary<string, object> st = root != null && root.ContainsKey("state") ? root["state"] as Dictionary<string, object> : null;
            if (st != null && st.ContainsKey("objects"))
            {
                System.Collections.ArrayList objArr = st["objects"] as System.Collections.ArrayList;
                if (objArr != null)
                {
                    foreach (object item in objArr)
                    {
                        Dictionary<string, object> od = item as Dictionary<string, object>;
                        if (od != null)
                        {
                            string t = Convert.ToString(od["objectType"]);
                            string n = Convert.ToString(od["name"]);
                            objs.Add((t == "VIEW" ? "[视图] " : "[数据表] ") + n);
                        }
                    }
                }
            }
            return objs;
        }

        public static AnalysisDataset LoadMysqlObjectViaGateway(string database, string objectName)
        {
            AiLlmConfig cfg = AiOfficeAndCrossSheetEngine.LoadLlmConfig();
            return LoadMysqlObjectDirectOrGateway(
                cfg != null ? cfg.MysqlHost : "127.0.0.1",
                cfg != null ? cfg.MysqlPort : 3306,
                cfg != null && !string.IsNullOrEmpty(cfg.MysqlUser) ? cfg.MysqlUser : "root",
                cfg != null ? cfg.MysqlPassword : "",
                database,
                objectName
            );
        }

        public static AnalysisDataset LoadMysqlObjectDirectOrGateway(
            string host,
            int port,
            string user,
            string password,
            string database,
            string objectName
        )
        {
            string cleanDb = SanitizeMysqlIdentifier(database);
            string rawObj = (objectName ?? "").Replace("[视图] ", "").Replace("[数据表] ", "").Trim();
            string cleanObj = SanitizeMysqlIdentifier(rawObj);
            if (string.IsNullOrEmpty(cleanDb) || string.IsNullOrEmpty(cleanObj))
            {
                throw new InvalidOperationException("数据库名或表/视图名不能为空。");
            }

            if (!string.IsNullOrEmpty(GeminiExcelMysqlAgent.FindMysqlCliPath()))
            {
                AiLlmConfig tempCfg = new AiLlmConfig
                {
                    MysqlHost = string.IsNullOrEmpty(host) ? "127.0.0.1" : host.Trim(),
                    MysqlPort = port > 0 ? port : 3306,
                    MysqlUser = string.IsNullOrEmpty(user) ? "root" : user.Trim(),
                    MysqlPassword = password ?? "",
                    MysqlDatabase = cleanDb
                };

                string metaSql = string.Format(
                    "SELECT COLUMN_NAME, DATA_TYPE, COLUMN_KEY, EXTRA, COLUMN_COMMENT FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_SCHEMA = '{0}' AND TABLE_NAME = '{1}' ORDER BY ORDINAL_POSITION;",
                    cleanDb.Replace("'", "''"),
                    cleanObj.Replace("'", "''")
                );
                MysqlTableResult metaRes = GeminiExcelMysqlAgent.ExecuteMysqlQuery(tempCfg, cleanDb, metaSql);
                if (!metaRes.Ok || metaRes.Rows.Count == 0)
                {
                    throw new InvalidOperationException("读取 MySQL 表结构失败：" + (metaRes.ErrorMessage ?? ("未找到对象 " + cleanDb + "." + cleanObj)));
                }

                string dataSql = string.Format("SELECT * FROM `{0}`.`{1}` LIMIT 5001;", cleanDb, cleanObj);
                MysqlTableResult dataRes = GeminiExcelMysqlAgent.ExecuteMysqlQuery(tempCfg, cleanDb, dataSql);
                if (!dataRes.Ok)
                {
                    throw new InvalidOperationException("读取 MySQL 数据失败：" + dataRes.ErrorMessage);
                }
                bool isTruncated = dataRes.Rows.Count > 5000;
                if (isTruncated)
                {
                    dataRes.Rows.RemoveRange(5000, dataRes.Rows.Count - 5000);
                }

                AnalysisDataset ds = new AnalysisDataset
                {
                    DatasetId = string.Format("mysql_{0}_{1}", cleanDb, cleanObj),
                    Name = string.Format("MySQL: {0}.{1}", cleanDb, cleanObj),
                    SourceType = "MYSQL",
                    MysqlDatabase = cleanDb,
                    MysqlObjectName = cleanObj,
                    IsTruncated = isTruncated,
                    SourceRowLimit = isTruncated ? 5000 : 0,
                    TruncatedMessage = isTruncated ? "提示：MySQL 源表超过 5,000 行，已截断载入前 5,000 行预览分析。" : "",
                    Description = string.Format("实时直连读取自 MySQL 数据库 {0}.{1}{2}", cleanDb, cleanObj, isTruncated ? "（已限 5,000 行预览）" : "")
                };

                List<DataColumnDef> derivedYmDefs = new List<DataColumnDef>();
                List<KeyValuePair<string, string>> derivedYmSourcePairs = new List<KeyValuePair<string, string>>();
                HashSet<string> existingColNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                for (int i = 0; i < metaRes.Rows.Count; i++)
                {
                    if (metaRes.Rows[i] != null && metaRes.Rows[i].Length > 0)
                        existingColNames.Add((metaRes.Rows[i][0] ?? "").Trim());
                }

                for (int c = 0; c < metaRes.Rows.Count; c++)
                {
                    string[] mr = metaRes.Rows[c];
                    string colName = mr.Length > 0 ? (mr[0] ?? "").Trim() : ("col_" + (c + 1));
                    string dataType = mr.Length > 1 ? (mr[1] ?? "").Trim().ToLowerInvariant() : "varchar";
                    string colKey = mr.Length > 2 ? (mr[2] ?? "").Trim().ToUpperInvariant() : "";
                    string extra = mr.Length > 3 ? (mr[3] ?? "").Trim().ToLowerInvariant() : "";
                    string comment = mr.Length > 4 ? (mr[4] ?? "").Trim() : "";

                    bool isNumericSql = dataType == "decimal" || dataType == "numeric" || dataType == "double" ||
                                        dataType == "float" || dataType == "real" || dataType == "int" ||
                                        dataType == "bigint" || dataType == "mediumint" || dataType == "smallint" || dataType == "tinyint";
                    bool isDateSql = dataType == "date" || dataType == "datetime" || dataType == "timestamp";

                    bool sampleLooksLongId = false;
                    int colDataIdx = c < dataRes.Columns.Count ? c : -1;
                    for (int idx = 0; idx < dataRes.Columns.Count; idx++)
                    {
                        if (string.Equals(dataRes.Columns[idx], colName, StringComparison.OrdinalIgnoreCase))
                        {
                            colDataIdx = idx;
                            break;
                        }
                    }
                    if (colDataIdx >= 0)
                    {
                        for (int r = 0; r < Math.Min(dataRes.Rows.Count, 50); r++)
                        {
                            if (colDataIdx < dataRes.Rows[r].Length)
                            {
                                string sv = (dataRes.Rows[r][colDataIdx] ?? "").Trim();
                                if ((sv.StartsWith("0") && sv.Length > 1 && !sv.StartsWith("0.")) || Regex.IsMatch(sv, @"^\d{15,}$"))
                                {
                                    sampleLooksLongId = true;
                                    break;
                                }
                            }
                        }
                    }

                    bool isCountLike = Regex.IsMatch(colName, @"(count|qty|quantity|num|数量|笔数|人数|单数)", RegexOptions.IgnoreCase);
                    bool isId = !isCountLike && (colKey == "PRI" || extra.Contains("auto_increment") || sampleLooksLongId || IdHeaderHintRe.IsMatch(colName) || (!string.IsNullOrEmpty(comment) && IdHeaderHintRe.IsMatch(comment)));

                    FieldSemanticRole role = isId
                        ? FieldSemanticRole.Identifier
                        : (isNumericSql ? FieldSemanticRole.Measure : FieldSemanticRole.Dimension);
                    bool isDateCol = isDateSql || (!isNumericSql && DateHeaderHintRe.IsMatch(colName));
                    bool isPctCol = role == FieldSemanticRole.Measure && (colName.IndexOf("rate", StringComparison.OrdinalIgnoreCase) >= 0 || colName.IndexOf("pct", StringComparison.OrdinalIgnoreCase) >= 0 || comment.Contains("率") || comment.Contains("占比"));

                    string disp = !string.IsNullOrEmpty(comment) && comment.Length <= 18 ? comment : colName;
                    string mysqlExpr = role == FieldSemanticRole.Measure
                        ? string.Format(isPctCol ? "COALESCE(ROUND(AVG(t.`{0}`), 4), 0)" : "COALESCE(ROUND(SUM(t.`{0}`), 2), 0)", colName)
                        : string.Format("t.`{0}`", colName);
                    string mysqlFormula = role == FieldSemanticRole.Measure
                        ? string.Format("=AGG(MySQL.`{0}`.`{1}`.`{2}`)（数据库直连实时读取）", cleanDb, cleanObj, colName)
                        : (role == FieldSemanticRole.Identifier
                            ? string.Format("MySQL 标识符列 `{0}`，强制 @ 文本写入防止 18 位长 ID 精度截断", colName)
                            : string.Format("MySQL 维度列 `{0}` (物理类型: {1})", colName, dataType.ToUpperInvariant()));

                    ds.Columns.Add(new DataColumnDef
                    {
                        Key = colName,
                        DisplayName = disp,
                        Role = role,
                        IsDate = isDateCol,
                        IsPercent = isPctCol,
                        GovernanceNote = isId ? "@长ID保真" : (isDateCol ? "日期维度" : ""),
                        SourceTableOrFile = string.Format("`{0}`.`{1}`", cleanDb, cleanObj),
                        SourceColumnName = colName,
                        SqlExpression = mysqlExpr,
                        FormulaExpression = mysqlFormula,
                        LogicDescription = string.Format("实时直连 MySQL `{0}`.`{1}` 物理字段 `{2}`（类型 {3}{4}），无需外部中转网关。",
                            cleanDb, cleanObj, colName, dataType.ToUpperInvariant(),
                            !string.IsNullOrEmpty(comment) ? ("，注释：" + comment) : "")
                    });

                    if (isDateSql && !existingColNames.Contains("order_month") && !existingColNames.Contains(colName + "_ym"))
                    {
                        string ymKey = colName + "_ym";
                        derivedYmDefs.Add(new DataColumnDef
                        {
                            Key = ymKey,
                            DisplayName = disp + "_年月",
                            Role = FieldSemanticRole.Dimension,
                            IsDate = true,
                            GovernanceNote = "衍生年月维",
                            SourceTableOrFile = string.Format("`{0}`.`{1}` (衍生计算字段)", cleanDb, cleanObj),
                            SourceColumnName = colName,
                            SqlExpression = string.Format("DATE_FORMAT(t.`{0}`, '%Y-%m')", colName),
                            FormulaExpression = string.Format("=LEFT(TEXT([{0}], \"yyyy-mm-dd\"), 7)", colName),
                            LogicDescription = string.Format("由 MySQL 日期列 `{0}` 自动衍生的 YYYY-MM 会计期间维度，便于按月交叉透视。", colName)
                        });
                        derivedYmSourcePairs.Add(new KeyValuePair<string, string>(ymKey, colName));
                    }
                }

                for (int i = 0; i < derivedYmDefs.Count; i++)
                {
                    ds.Columns.Add(derivedYmDefs[i]);
                }

                Dictionary<string, int> dataColIndexByKey = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
                for (int idx = 0; idx < dataRes.Columns.Count; idx++)
                {
                    dataColIndexByKey[dataRes.Columns[idx]] = idx;
                }

                for (int r = 0; r < dataRes.Rows.Count; r++)
                {
                    string[] rawCells = dataRes.Rows[r];
                    if (rawCells == null) continue;
                    Dictionary<string, object> rec = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
                    for (int c = 0; c < ds.Columns.Count; c++)
                    {
                        DataColumnDef colDef = ds.Columns[c];
                        int srcIdx;
                        if (!dataColIndexByKey.TryGetValue(colDef.Key, out srcIdx)) continue;
                        string rawStr = srcIdx >= 0 && srcIdx < rawCells.Length ? (rawCells[srcIdx] ?? "") : "";
                        if (rawStr == "NULL") rawStr = "";

                        if (colDef.Role == FieldSemanticRole.Measure)
                        {
                            double dVal = 0;
                            double.TryParse(rawStr, NumberStyles.Any, CultureInfo.InvariantCulture, out dVal);
                            rec[colDef.Key] = dVal;
                        }
                        else if (colDef.IsDate && rawStr.Length >= 10)
                        {
                            string iso;
                            if (TryNormalizeDate(rawStr.Substring(0, 10), out iso)) rec[colDef.Key] = iso;
                            else rec[colDef.Key] = rawStr;
                        }
                        else
                        {
                            rec[colDef.Key] = rawStr;
                        }
                    }

                    for (int d = 0; d < derivedYmSourcePairs.Count; d++)
                    {
                        string ymKey = derivedYmSourcePairs[d].Key;
                        string srcCol = derivedYmSourcePairs[d].Value;
                        string dv = rec.ContainsKey(srcCol) && rec[srcCol] != null ? Convert.ToString(rec[srcCol]) : "";
                        rec[ymKey] = (dv.Length >= 7 && Regex.IsMatch(dv, @"^\d{4}-\d{2}")) ? dv.Substring(0, 7) : dv;
                    }
                    ds.Rows.Add(rec);
                }

                ds.GovernanceLogs.Add(string.Format("已原生直连 MySQL 读取 {0}.{1} 共 {2} 条记录、{3} 个字段（无网关依赖）{4}。",
                    cleanDb, cleanObj, ds.Rows.Count, ds.Columns.Count, isTruncated ? " [⚠ 超过5,000行已截断预览]" : ""));
                return ds;
            }

            return LoadMysqlObjectOnlyViaHttpGateway(cleanDb, cleanObj);
        }

        private static string SanitizeMysqlIdentifier(string raw)
        {
            if (string.IsNullOrEmpty(raw)) return "";
            string trimmed = raw.Trim().Trim('`');
            return Regex.Replace(trimmed, @"[^A-Za-z0-9_\u4e00-\u9fa5$]", "");
        }

        public static List<string> ConnectHttpGatewayMysqlAndListObjects(
            string host,
            int port,
            string user,
            string password,
            out string defaultDb,
            out List<string> databases
        )
        {
            defaultDb = "";
            databases = new List<string>();

            JavaScriptSerializer js = new JavaScriptSerializer();
            js.MaxJsonLength = 32 * 1024 * 1024;

            string csrf = FetchGatewayCsrf(js);
            string body = js.Serialize(new Dictionary<string, object>
            {
                { "host", host },
                { "port", port },
                { "user", user },
                { "password", password }
            });

            string resp = PostGatewayJson("https://127.0.0.1:3401/api/mysql/connect", body, csrf);
            Dictionary<string, object> root = js.Deserialize<Dictionary<string, object>>(resp);
            if (!Convert.ToBoolean(root["ok"]))
            {
                throw new InvalidOperationException(root.ContainsKey("message") ? Convert.ToString(root["message"]) : "MySQL 连接失败");
            }

            Dictionary<string, object> st = root["state"] as Dictionary<string, object>;
            if (st != null)
            {
                defaultDb = st.ContainsKey("currentDatabase") && st["currentDatabase"] != null ? Convert.ToString(st["currentDatabase"]) : "";
                System.Collections.ArrayList dbs = st["databases"] as System.Collections.ArrayList;
                if (dbs != null)
                {
                    foreach (object d in dbs) databases.Add(Convert.ToString(d));
                }
                List<string> objs = new List<string>();
                System.Collections.ArrayList objArr = st["objects"] as System.Collections.ArrayList;
                if (objArr != null)
                {
                    foreach (object item in objArr)
                    {
                        Dictionary<string, object> od = item as Dictionary<string, object>;
                        if (od != null)
                        {
                            string t = Convert.ToString(od["objectType"]);
                            string n = Convert.ToString(od["name"]);
                            objs.Add((t == "VIEW" ? "[视图] " : "[数据表] ") + n);
                        }
                    }
                }
                return objs;
            }
            return new List<string>();
        }

        public static AnalysisDataset LoadMysqlObjectOnlyViaHttpGateway(string database, string objectName)
        {
            JavaScriptSerializer js = new JavaScriptSerializer();
            js.MaxJsonLength = 32 * 1024 * 1024;
            string csrf = FetchGatewayCsrf(js);

            // Switch DB first if needed
            PostGatewayJson("https://127.0.0.1:3401/api/mysql/switch-db", js.Serialize(new Dictionary<string, object> { { "database", database } }), csrf);

            string selResp = PostGatewayJson(
                "https://127.0.0.1:3401/api/mysql/select-object",
                js.Serialize(new Dictionary<string, object> { { "database", database }, { "objectName", objectName } }),
                csrf
            );
            Dictionary<string, object> selObj = js.Deserialize<Dictionary<string, object>>(selResp);
            if (!Convert.ToBoolean(selObj["ok"]))
            {
                throw new InvalidOperationException(selObj.ContainsKey("message") ? Convert.ToString(selObj["message"]) : "加载 MySQL 表/视图失败");
            }

            Dictionary<string, object> dsMeta = selObj["dataset"] as Dictionary<string, object>;
            string datasetId = Convert.ToString(dsMeta["datasetId"]);
            string datasetVer = Convert.ToString(dsMeta["datasetVersion"]);
            System.Collections.ArrayList fieldsArr = selObj["fields"] as System.Collections.ArrayList;

            AnalysisDataset ds = new AnalysisDataset();
            ds.DatasetId = datasetId;
            ds.Name = string.Format("MySQL: {0}.{1}", database, objectName);
            ds.SourceType = "MYSQL";
            ds.Description = string.Format("实时读取自 MySQL 数据库 {0}.{1}", database, objectName);

            List<Dictionary<string, object>> rowNodes = new List<Dictionary<string, object>>();
            List<Dictionary<string, object>> colNodes = new List<Dictionary<string, object>>();
            List<string> realFieldRefs = new List<string>();

            foreach (object fObj in fieldsArr)
            {
                Dictionary<string, object> fd = fObj as Dictionary<string, object>;
                if (fd == null) continue;
                if (fd.ContainsKey("isSystemCount") && Convert.ToBoolean(fd["isSystemCount"])) continue;
                string fRef = Convert.ToString(fd["fieldRef"]);
                string colName = Convert.ToString(fd["columnName"]);
                string disp = Convert.ToString(fd["displayName"]);
                string sem = Convert.ToString(fd["semanticType"]);
                string logType = Convert.ToString(fd["logicalType"]);

                FieldSemanticRole role = sem == "MEASURE"
                    ? FieldSemanticRole.Measure
                    : (sem == "IDENTIFIER" ? FieldSemanticRole.Identifier : FieldSemanticRole.Dimension);

                string mysqlExpr = role == FieldSemanticRole.Measure
                    ? string.Format("COALESCE(ROUND(SUM(t.`{0}`), 2), 0)", colName)
                    : string.Format("t.`{0}`", colName);
                string mysqlFormula = role == FieldSemanticRole.Measure
                    ? string.Format("=AGG(MySQL.{0}.{1}.`{2}`)（由数据库实时聚合后读取）", database, objectName, colName)
                    : (role == FieldSemanticRole.Identifier
                        ? string.Format("MySQL 标识符列 `{0}`，强制 @ 文本写入防止长 ID 精度截断", colName)
                        : string.Format("MySQL 维度列 `{0}` (逻辑类型: {1})", colName, logType));

                ds.Columns.Add(new DataColumnDef
                {
                    Key = colName,
                    DisplayName = disp,
                    Role = role,
                    IsDate = logType == "DATE" || logType == "DATETIME",
                    SourceTableOrFile = string.Format("`{0}`.`{1}`", database, objectName),
                    SourceColumnName = colName,
                    SqlExpression = mysqlExpr,
                    FormulaExpression = mysqlFormula,
                    LogicDescription = string.Format("实时直连 MySQL 表/视图 `{0}`.`{1}` 的物理字段 `{2}`（类型 {3}），采用只读参数化 SQL 查询。", database, objectName, colName, logType)
                });
                realFieldRefs.Add(fRef);
            }

            for (int i = 0; i < realFieldRefs.Count; i++)
            {
                Dictionary<string, object> node = new Dictionary<string, object>
                {
                    { "kind", "DIMENSION" },
                    { "fieldRef", realFieldRefs[i] }
                };
                if (i == 0) rowNodes.Add(node);
                else colNodes.Add(node);
            }

            Dictionary<string, object> querySpec = new Dictionary<string, object>
            {
                { "specVersion", 2 },
                { "reportId", "rep_native_mysql" },
                { "datasetId", datasetId },
                { "datasetVersion", datasetVer },
                { "mode", "DETAIL" },
                { "layoutVersion", 1 },
                { "layout", new Dictionary<string, object> { { "rows", rowNodes }, { "columns", colNodes } } },
                { "filters", new Dictionary<string, object> { { "operator", "AND" }, { "conditions", new object[0] } } },
                { "totals", new Dictionary<string, object> { { "rowTotals", false }, { "columnTotals", false }, { "grandTotal", false } } },
                { "limits", new Dictionary<string, object> { { "maxRows", 5000 }, { "maxColumns", 100 }, { "maxCells", 500000 }, { "maxBytes", 16777216 } } }
            };

            string qResp = PostGatewayJson(
                "https://127.0.0.1:3401/api/query",
                js.Serialize(new Dictionary<string, object> { { "spec", querySpec }, { "destination", "WORKBOOK" } }),
                csrf
            );
            Dictionary<string, object> qRoot = js.Deserialize<Dictionary<string, object>>(qResp);
            Dictionary<string, object> detail = qRoot.ContainsKey("detail") ? qRoot["detail"] as Dictionary<string, object> : null;
            if (detail != null)
            {
                System.Collections.ArrayList rowsList = detail["rows"] as System.Collections.ArrayList;
                if (rowsList != null)
                {
                    foreach (object rObj in rowsList)
                    {
                        System.Collections.ArrayList cells = rObj as System.Collections.ArrayList;
                        if (cells == null) continue;
                        Dictionary<string, object> rec = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
                        for (int c = 0; c < ds.Columns.Count && c < cells.Count; c++)
                        {
                            DataColumnDef colDef = ds.Columns[c];
                            object rawCell = cells[c];
                            if (colDef.Role == FieldSemanticRole.Measure)
                            {
                                double dVal = 0;
                                if (rawCell != null) double.TryParse(Convert.ToString(rawCell), NumberStyles.Any, CultureInfo.InvariantCulture, out dVal);
                                rec[colDef.Key] = dVal;
                            }
                            else
                            {
                                rec[colDef.Key] = rawCell != null ? Convert.ToString(rawCell) : "";
                            }
                        }
                        ds.Rows.Add(rec);
                    }
                }
            }

            ds.GovernanceLogs.Add(string.Format("已从 MySQL 实时读取 {0}.{1} 共 {2} 条记录。", database, objectName, ds.Rows.Count));
            return ds;
        }

        private sealed class LoopbackTlsScope : IDisposable
        {
            private readonly RemoteCertificateValidationCallback _prev;
            public LoopbackTlsScope()
            {
                ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12;
                _prev = ServicePointManager.ServerCertificateValidationCallback;
                ServicePointManager.ServerCertificateValidationCallback = delegate(object sender, X509Certificate cert, X509Chain chain, SslPolicyErrors errors)
                {
                    if (errors == SslPolicyErrors.None) return true;
                    HttpWebRequest req = sender as HttpWebRequest;
                    if (req != null && req.RequestUri != null &&
                        (string.Equals(req.RequestUri.Host, "127.0.0.1", StringComparison.OrdinalIgnoreCase) ||
                         string.Equals(req.RequestUri.Host, "localhost", StringComparison.OrdinalIgnoreCase)))
                    {
                        return true;
                    }
                    return _prev != null ? _prev(sender, cert, chain, errors) : false;
                };
            }
            public void Dispose()
            {
                ServicePointManager.ServerCertificateValidationCallback = _prev;
            }
        }

        private static string FetchGatewayCsrf(JavaScriptSerializer js)
        {
            using (new LoopbackTlsScope())
            {
                HttpWebRequest req = (HttpWebRequest)WebRequest.Create("https://127.0.0.1:3401/api/bootstrap");
                req.Method = "GET";
                req.Timeout = 4000;
                req.Proxy = null;
                using (HttpWebResponse resp = (HttpWebResponse)req.GetResponse())
                using (StreamReader sr = new StreamReader(resp.GetResponseStream(), Encoding.UTF8))
                {
                    Dictionary<string, object> d = js.Deserialize<Dictionary<string, object>>(sr.ReadToEnd());
                    return Convert.ToString(d["csrfToken"]);
                }
            }
        }

        private static string PostGatewayJson(string url, string jsonBody, string csrf)
        {
            using (new LoopbackTlsScope())
            {
                HttpWebRequest req = (HttpWebRequest)WebRequest.Create(url);
                req.Method = "POST";
                req.ContentType = "application/json";
                req.Headers["Origin"] = "https://127.0.0.1:3401";
                req.Headers["x-sapao-csrf"] = csrf;
                req.Headers["x-demo-role"] = "ANALYST";
                req.Timeout = 10000;
                req.Proxy = null;

                byte[] payload = Encoding.UTF8.GetBytes(jsonBody);
                req.ContentLength = payload.Length;
                using (Stream st = req.GetRequestStream())
                {
                    st.Write(payload, 0, payload.Length);
                }
                try
                {
                    using (HttpWebResponse resp = (HttpWebResponse)req.GetResponse())
                    using (StreamReader sr = new StreamReader(resp.GetResponseStream(), Encoding.UTF8))
                    {
                        return sr.ReadToEnd();
                    }
                }
                catch (WebException wex)
                {
                    if (wex.Response != null)
                    {
                        using (StreamReader sr = new StreamReader(wex.Response.GetResponseStream(), Encoding.UTF8))
                        {
                            return sr.ReadToEnd();
                        }
                    }
                    throw new InvalidOperationException("本地数据网关 (https://127.0.0.1:3401) 未响应，请确认网关已启动或使用内置/本地Excel数据源。");
                }
            }
        }
    }
}
