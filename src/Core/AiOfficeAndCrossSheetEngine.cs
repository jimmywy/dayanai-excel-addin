using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Net;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Web.Script.Serialization;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;

namespace DataPrism.ExcelAddin
{
    public class SheetColumnMeta
    {
        public int ColIndex; // 1-based
        public string ColLetter;
        public string HeaderName;
        public bool IsMostlyNumeric;
    }

    public class SheetSchemaInfo
    {
        public string SheetName;
        public int HeaderRow;
        public int DataStartRow;
        public int DataEndRow;
        public List<SheetColumnMeta> Columns = new List<SheetColumnMeta>();

        public SheetColumnMeta FindCol(string nameOrLetter)
        {
            if (string.IsNullOrEmpty(nameOrLetter)) return null;
            string q = nameOrLetter.Trim();
            for (int i = 0; i < Columns.Count; i++)
            {
                if (string.Equals(Columns[i].HeaderName, q, StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(Columns[i].ColLetter, q, StringComparison.OrdinalIgnoreCase))
                {
                    return Columns[i];
                }
            }
            for (int i = 0; i < Columns.Count; i++)
            {
                if (Columns[i].HeaderName.IndexOf(q, StringComparison.OrdinalIgnoreCase) >= 0 ||
                    q.IndexOf(Columns[i].HeaderName, StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    return Columns[i];
                }
            }
            return null;
        }
    }

    public class AiLlmConfig
    {
        public bool Enabled { get; set; }
        public string ProviderType { get; set; }      // GEMINI_NATIVE, GEMINI_VERTEX, OPENAI_COMPAT
        public string AuthSendMode { get; set; }      // X_GOOG_API_KEY, QUERY_PARAM, BEARER
        public string ApiEndpoint { get; set; }
        public string ApiKey { get; set; }
        public string GcpProjectId { get; set; }
        public string GcpProjectNumber { get; set; }
        public string GcpLocation { get; set; }
        public string ModelName { get; set; }
        public bool AutoFailoverModels { get; set; }
        public double Temperature { get; set; }
        public int MaxOutputTokens { get; set; }
        public string ProxyMode { get; set; }         // SYSTEM, DIRECT, CUSTOM
        public string CustomProxyUrl { get; set; }
        public int TimeoutSeconds { get; set; }

        // MySQL Agent Connection Settings
        public string MysqlHost { get; set; }
        public int MysqlPort { get; set; }
        public string MysqlDatabase { get; set; }
        public string MysqlUser { get; set; }
        public string MysqlPassword { get; set; }
        public bool AllowMysqlWrite { get; set; }

        public AiLlmConfig()
        {
            Enabled = true;
            ProviderType = "GEMINI_NATIVE";
            AuthSendMode = "X_GOOG_API_KEY";
            ApiEndpoint = "https://generativelanguage.googleapis.com/v1beta";
            ApiKey = "";
            GcpProjectId = "";
            GcpProjectNumber = "";
            GcpLocation = "global";
            ModelName = "gemini-3.6-flash";
            AutoFailoverModels = true;
            Temperature = 0.1;
            MaxOutputTokens = 4096;
            ProxyMode = "SYSTEM";
            CustomProxyUrl = "http://127.0.0.1:7890";
            TimeoutSeconds = 35;

            MysqlHost = "127.0.0.1";
            MysqlPort = 3306;
            MysqlDatabase = "";
            MysqlUser = "root";
            MysqlPassword = "";
            AllowMysqlWrite = false;
        }
    }

    /// <summary>
    /// Implements AI Office & Cross-Sheet Operations inside Native Excel:
    /// 1. Cross-Sheet Smart Lookup (INDEX/MATCH formula or static value + LEFT JOIN hover tooltip)
    /// 2. Multi-Sheet Header-Aligned Consolidation (UNION ALL + summary row dedup + lineage column)
    /// 3. Two-Sheet Variance & Missing-Key Reconciliation Report
    /// 4. Workbook Interactive Hyperlink TOC & Formula Health Scanner
    /// 5. Natural-Language-to-Excel-Formula Compiler, Formula Logic Explainer & #N/A/#DIV/0! Error Doctor
    /// 6. Smart Cleaning, Regex Field Extraction & IQR Outlier Highlighting
    /// 7. AI Executive Insight Dashboard with Native Embedded Excel ChartObjects
    /// </summary>
    public static class AiOfficeAndCrossSheetEngine
    {
        private static readonly Regex SummaryRowWordRe = new Regex(@"^(?:合计|总计|小计|本页合计|汇总|total|subtotal|grand\s*total)$", RegexOptions.Compiled | RegexOptions.IgnoreCase);
        public static Action<string, bool> BeforeWorkbookMutationHook;

        private static void NotifyBeforeMutation(string actionDesc, bool captureAllSheets)
        {
            if (BeforeWorkbookMutationHook != null)
            {
                try { BeforeWorkbookMutationHook(actionDesc, captureAllSheets); } catch { }
            }
        }

        #region Schema Discovery & Helpers

        public static Excel.Worksheet FindSheet(Excel.Workbook wb, string sheetName)
        {
            if (wb == null || string.IsNullOrEmpty(sheetName)) return null;
            foreach (Excel.Worksheet ws in wb.Worksheets)
            {
                if (string.Equals(ws.Name, sheetName.Trim(), StringComparison.OrdinalIgnoreCase))
                    return ws;
            }
            return null;
        }

        public static Excel.Worksheet FindOrCreateSheet(Excel.Workbook wb, string preferredName)
        {
            string clean = SanitizeSheetName(preferredName);
            Excel.Worksheet existing = FindSheet(wb, clean);
            if (existing != null)
            {
                existing.Cells.ClearComments();
                existing.Cells.Clear();
                return existing;
            }
            Excel.Worksheet added = (Excel.Worksheet)wb.Worksheets.Add(Type.Missing, wb.Worksheets[wb.Worksheets.Count], Type.Missing, Type.Missing);
            try { added.Name = clean; } catch { }
            return added;
        }

        public static string SanitizeSheetName(string raw)
        {
            string s = (raw ?? "AI工作表").Replace(":", "_").Replace("\\", "_").Replace("/", "_").Replace("?", "_").Replace("*", "_").Replace("[", "_").Replace("]", "_").Trim();
            if (s.Length == 0) s = "AI工作表";
            return s.Length > 26 ? s.Substring(0, 26) : s;
        }

        public static string EscapeExcelSheetRef(string sheetName)
        {
            return "'" + (sheetName ?? "").Replace("'", "''") + "'";
        }

        public static SheetSchemaInfo InspectSheetSchema(Excel.Worksheet ws)
        {
            if (ws == null) return null;
            Excel.Range used = ws.UsedRange;
            if (used == null) return null;

            int rCount = used.Rows.Count;
            int cCount = used.Columns.Count;
            int baseR = used.Row;
            int baseC = used.Column;
            if (rCount < 1 || cCount < 1) return null;

            object rawVal = used.Value2;
            object[,] mat = rawVal as object[,];

            // Detect real header row within first 6 rows (handles DataPrism Row 3/4 headers and messy Row 1 banners!)
            int bestRelRow = 1;
            int bestScore = -1;
            for (int r = 1; r <= Math.Min(rCount, 6); r++)
            {
                int nonEmpty = 0;
                int textLike = 0;
                for (int c = 1; c <= cCount; c++)
                {
                    object v = mat != null ? mat[r, c] : (rCount == 1 && cCount == 1 ? rawVal : null);
                    string sv = v != null ? Convert.ToString(v).Trim() : "";
                    if (sv.Length > 0)
                    {
                        nonEmpty++;
                        double dummy;
                        if (!double.TryParse(sv, NumberStyles.Any, CultureInfo.InvariantCulture, out dummy))
                            textLike++;
                    }
                }
                if (nonEmpty <= 1 && cCount >= 3) continue; // Skip title/subtitle banners
                int score = nonEmpty * 2 + textLike * 3;
                if (score > bestScore)
                {
                    bestScore = score;
                    bestRelRow = r;
                }
            }

            int absHeaderRow = baseR + bestRelRow - 1;
            int absEndRow = baseR + rCount - 1;
            // Trim trailing completely blank or grand-total row when determining data range
            while (absEndRow > absHeaderRow)
            {
                int relR = absEndRow - baseR + 1;
                bool any = false;
                string firstTxt = "";
                for (int c = 1; c <= cCount; c++)
                {
                    object v = mat != null ? mat[relR, c] : null;
                    string sv = v != null ? Convert.ToString(v).Trim() : "";
                    if (sv.Length > 0)
                    {
                        any = true;
                        if (firstTxt.Length == 0) firstTxt = sv;
                    }
                }
                if (!any || SummaryRowWordRe.IsMatch(firstTxt))
                {
                    absEndRow--;
                }
                else break;
            }

            SheetSchemaInfo info = new SheetSchemaInfo
            {
                SheetName = ws.Name,
                HeaderRow = absHeaderRow,
                DataStartRow = Math.Min(absHeaderRow + 1, baseR + rCount - 1),
                DataEndRow = Math.Max(absHeaderRow + 1, absEndRow)
            };

            for (int c = 1; c <= cCount; c++)
            {
                object hv = mat != null ? mat[bestRelRow, c] : null;
                string hName = hv != null ? Convert.ToString(hv).Replace("\r", "").Replace("\n", " ").Trim() : "";
                if (string.IsNullOrEmpty(hName)) continue;

                int absCol = baseC + c - 1;
                int numCnt = 0, sampleCnt = 0;
                for (int rr = bestRelRow + 1; rr <= Math.Min(rCount, bestRelRow + 30); rr++)
                {
                    object cv = mat != null ? mat[rr, c] : null;
                    if (cv == null) continue;
                    string cs = Convert.ToString(cv).Trim();
                    if (cs.Length == 0) continue;
                    sampleCnt++;
                    double d;
                    bool wd, ip;
                    if (cv is double || cv is int || DataProvidersAndGovernance.TryParseExcelNumber(cs, out d, out wd, out ip))
                        numCnt++;
                }

                info.Columns.Add(new SheetColumnMeta
                {
                    ColIndex = absCol,
                    ColLetter = ExcelSheetRenderer.ColIndexToLetters(absCol),
                    HeaderName = hName,
                    IsMostlyNumeric = sampleCnt > 0 && ((double)numCnt / sampleCnt >= 0.7)
                });
            }

            return info;
        }

        public static void AttachHoverLogicComment(Excel.Range headerCell, string text)
        {
            if (!FieldLogicExplainer.FieldDescriptionsEnabled) return;
            if (headerCell == null || string.IsNullOrEmpty(text)) return;
            try
            {
                headerCell.ClearComments();
                Excel.Comment cmt = headerCell.AddComment(text);
                if (cmt != null)
                {
                    cmt.Visible = false;
                    if (cmt.Shape != null)
                    {
                        cmt.Shape.Width = 315;
                        cmt.Shape.Height = 145;
                    }
                }
            }
            catch { }
        }

        #endregion

        #region 1. Cross-Sheet Demo Workbook Pack

        public static string GenerateCrossSheetDemoWorkbook(Excel.Application app)
        {
            if (app == null) return "NO_APP";
            if (app.Workbooks.Count == 0) app.Workbooks.Add(Type.Missing);
            NotifyBeforeMutation("生成多表实战演练包", false);
            Excel.Workbook wb = app.ActiveWorkbook;

            bool prevUpdating = app.ScreenUpdating;
            app.ScreenUpdating = false;
            try
            {
                // Sheet 1: 产品标准价目表 (Master Lookup Table)
                Excel.Worksheet wsPrice = FindOrCreateSheet(wb, "产品标准价目表");
                object[,] priceData = new object[,]
                {
                    { "产品编码", "产品标准名称", "所属产品线", "标准单价", "交付成本价" },
                    { "P-101", "数棱分析云企业版", "智能分析云平台", 25000.0, 6500.0 },
                    { "P-102", "全域数据治理网关", "数据治理套件",   18000.0, 4800.0 },
                    { "P-103", "湖仓实时计算引擎", "实时数仓引擎",   32000.0, 9200.0 },
                    { "P-104", "全面预算合并模块", "智能分析云平台", 22000.0, 5500.0 }
                };
                wsPrice.Range["A1:E5"].Value2 = priceData;
                StyleSimpleSheet(wsPrice, 1, 5, 5);

                // Sheet 2: 订单销售流水 (Fact sheet needing Cross-Sheet Lookup & AI Formula!)
                Excel.Worksheet wsOrders = FindOrCreateSheet(wb, "订单销售流水");
                object[,] orderData = new object[,]
                {
                    { "订单编号", "销售大区", "客户名称", "产品编码", "签约数量", "签约日期", "客户联系人信息" },
                    { "SO-20260101", "华东大区", "上海远景智能集团", "P-101", 10, "2026-01-12", "张经理 13812345678 (vip@yuanjing.cn)" },
                    { "SO-20260102", "华南大区", "深圳星瀚科技",     "P-103", 8,  "2026-01-19", "李总监 13987654321 (li@xinghan.com)" },
                    { "SO-20260203", "华北大区", "北京京华能源集团", "P-102", 15, "2026-02-08", "王主任 13611112222 (wang@jinghua.cn)" },
                    { "SO-20260204", "华东大区", "浙江数联控股",     "P-104", 6,  "2026-02-21", "赵总 13733334444 (zhao@shulian.cn)" },
                    { "SO-20260305", "西南大区", "成都天府数字科创", "P-101", 9,  "2026-03-05", "陈工 13566668888 (chen@tianfu.cn)" },
                    { "SO-20260306", "华南大区", "广州粤通商贸",     "P-102", 12, "2026-03-16", "刘经理 18699990000 (liu@yuetong.com)" }
                };
                wsOrders.Range["A1:G7"].Value2 = orderData;
                StyleSimpleSheet(wsOrders, 1, 7, 7);

                // Sheet 3 & Sheet 4: 华东分部月报 & 华南分部月报 (Different column order + manual 合计 row for Cross-Sheet Merge & Reconcile!)
                Excel.Worksheet wsEast = FindOrCreateSheet(wb, "华东分部月报");
                object[,] eastData = new object[,]
                {
                    { "会计期间", "业务部门", "产品类别", "预算金额", "实际销售额" },
                    { "2026-01", "华东一部", "智能分析云平台", 240000.0, 250000.0 },
                    { "2026-02", "华东二部", "数据治理套件",   150000.0, 132000.0 },
                    { "2026-03", "华东一部", "实时数仓引擎",   280000.0, 310000.0 },
                    { "合计",     "",         "",               670000.0, 692000.0 }
                };
                wsEast.Range["A1:E5"].Value2 = eastData;
                StyleSimpleSheet(wsEast, 1, 5, 5);

                Excel.Worksheet wsSouth = FindOrCreateSheet(wb, "华南分部月报");
                object[,] southData = new object[,]
                {
                    { "会计期间", "产品类别", "业务部门", "实际销售额", "预算金额" },
                    { "2026-01", "实时数仓引擎",   "华南一部", 256000.0, 240000.0 },
                    { "2026-02", "智能分析云平台", "华南二部", 198000.0, 200000.0 },
                    { "2026-03", "数据治理套件",   "华南一部", 216000.0, 180000.0 },
                    { "合计",     "",               "",         670000.0, 620000.0 }
                };
                wsSouth.Range["A1:E5"].Value2 = southData;
                StyleSimpleSheet(wsSouth, 1, 5, 5);

                ((Excel._Worksheet)wsOrders).Activate();
                return "CREATED:订单销售流水,产品标准价目表,华东分部月报,华南分部月报";
            }
            finally
            {
                app.ScreenUpdating = prevUpdating;
            }
        }

        private static void StyleSimpleSheet(Excel.Worksheet ws, int hdrRow, int endRow, int endCol)
        {
            Excel.Range all = ws.Range[ExcelSheetRenderer.ToA1(hdrRow, 1), ExcelSheetRenderer.ToA1(endRow, endCol)];
            all.Font.Name = "Microsoft YaHei UI";
            all.Font.Size = 10;
            all.Borders.LineStyle = Excel.XlLineStyle.xlContinuous;
            all.Borders.Color = ColorTranslator.ToOle(Color.FromArgb(203, 213, 225));

            Excel.Range hdr = ws.Range[ExcelSheetRenderer.ToA1(hdrRow, 1), ExcelSheetRenderer.ToA1(hdrRow, endCol)];
            hdr.Font.Bold = true;
            hdr.Interior.Color = ColorTranslator.ToOle(Color.FromArgb(219, 234, 254));
            hdr.Font.Color = ColorTranslator.ToOle(Color.FromArgb(15, 59, 102));
            ws.Columns.AutoFit();
        }

        #endregion

        #region 2. Cross-Sheet Smart Lookup (INDEX/MATCH Formula or Static Join)

        public static string ExecuteCrossSheetLookup(
            Excel.Workbook wb,
            string targetSheetName,
            string targetKeyHeader,
            string sourceSheetName,
            string sourceKeyHeader,
            string returnHeadersCsv,
            bool writeDynamicFormula
        )
        {
            Excel.Worksheet targetWs = FindSheet(wb, targetSheetName);
            Excel.Worksheet sourceWs = FindSheet(wb, sourceSheetName);
            if (targetWs == null || sourceWs == null)
                return "ERROR:未找到目标工作表或源匹配工作表。";

            SheetSchemaInfo tSchema = InspectSheetSchema(targetWs);
            SheetSchemaInfo sSchema = InspectSheetSchema(sourceWs);
            if (tSchema == null || sSchema == null)
                return "ERROR:工作表缺少可识别的表头与数据区域。";

            SheetColumnMeta tKey = tSchema.FindCol(targetKeyHeader);
            SheetColumnMeta sKey = sSchema.FindCol(sourceKeyHeader);
            if (tKey == null || sKey == null)
                return "ERROR:未找到指定的关联键列（" + targetKeyHeader + " / " + sourceKeyHeader + "）。";

            string[] reqCols = (returnHeadersCsv ?? "").Split(new char[] { ',', '，', ';' }, StringSplitOptions.RemoveEmptyEntries);
            List<SheetColumnMeta> retCols = new List<SheetColumnMeta>();
            for (int i = 0; i < reqCols.Length; i++)
            {
                SheetColumnMeta rc = sSchema.FindCol(reqCols[i].Trim());
                if (rc != null) retCols.Add(rc);
            }
            if (retCols.Count == 0) return "ERROR:未找到要拉取的返回字段列。";
            NotifyBeforeMutation("跨表智能关联匹配", true);

            // Build in-memory lookup dictionary in case !writeDynamicFormula
            Dictionary<string, Dictionary<int, object>> memMap = new Dictionary<string, Dictionary<int, object>>(StringComparer.OrdinalIgnoreCase);
            if (!writeDynamicFormula)
            {
                for (int r = sSchema.DataStartRow; r <= sSchema.DataEndRow; r++)
                {
                    string kv = Convert.ToString(((Excel.Range)sourceWs.Cells[r, sKey.ColIndex]).Value2 ?? "").Trim();
                    if (kv.Length == 0 || memMap.ContainsKey(kv)) continue;
                    Dictionary<int, object> rowDict = new Dictionary<int, object>();
                    for (int i = 0; i < retCols.Count; i++)
                    {
                        rowDict[retCols[i].ColIndex] = ((Excel.Range)sourceWs.Cells[r, retCols[i].ColIndex]).Value2;
                    }
                    memMap[kv] = rowDict;
                }
            }

            int nextAppendCol = 1;
            for (int i = 0; i < tSchema.Columns.Count; i++)
            {
                if (tSchema.Columns[i].ColIndex >= nextAppendCol)
                    nextAppendCol = tSchema.Columns[i].ColIndex + 1;
            }

            string srcSheetEsc = EscapeExcelSheetRef(sourceWs.Name);
            int rowCount = Math.Max(1, tSchema.DataEndRow - tSchema.DataStartRow + 1);

            for (int i = 0; i < retCols.Count; i++)
            {
                SheetColumnMeta rc = retCols[i];
                int destCol = nextAppendCol + i;
                string destColLetter = ExcelSheetRenderer.ColIndexToLetters(destCol);

                Excel.Range hdrCell = (Excel.Range)targetWs.Cells[tSchema.HeaderRow, destCol];
                hdrCell.Value2 = rc.HeaderName;
                hdrCell.Font.Bold = true;
                hdrCell.Interior.Color = ColorTranslator.ToOle(Color.FromArgb(209, 250, 229));
                hdrCell.Font.Color = ColorTranslator.ToOle(Color.FromArgb(6, 78, 59));

                string sampleFormula = string.Format(
                    "=IFERROR(INDEX({0}!${1}${2}:${1}${3}, MATCH({4}{5}, {0}!${6}${2}:${6}${3}, 0)), \"\")",
                    srcSheetEsc, rc.ColLetter, sSchema.DataStartRow, sSchema.DataEndRow,
                    tKey.ColLetter, tSchema.DataStartRow, sKey.ColLetter
                );

                if (writeDynamicFormula)
                {
                    Excel.Range destRange = targetWs.Range[
                        destColLetter + tSchema.DataStartRow.ToString(),
                        destColLetter + tSchema.DataEndRow.ToString()
                    ];
                    // Writing formula to top cell and filling / assigning relative formula range in Excel!
                    ((Excel.Range)targetWs.Cells[tSchema.DataStartRow, destCol]).Formula = sampleFormula;
                    if (rowCount > 1)
                    {
                        ((Excel.Range)targetWs.Cells[tSchema.DataStartRow, destCol]).AutoFill(destRange, Excel.XlAutoFillType.xlFillDefault);
                    }
                }
                else
                {
                    for (int r = tSchema.DataStartRow; r <= tSchema.DataEndRow; r++)
                    {
                        string kVal = Convert.ToString(((Excel.Range)targetWs.Cells[r, tKey.ColIndex]).Value2 ?? "").Trim();
                        Dictionary<int, object> hit;
                        if (memMap.TryGetValue(kVal, out hit))
                        {
                            ((Excel.Range)targetWs.Cells[r, destCol]).Value2 = hit[rc.ColIndex];
                        }
                    }
                }

                string hoverSql = string.Format(
                    "【字段】{0} (跨Sheet关联匹配字段)\r\n" +
                    "【来源】{1}.{0} (按 [{2}] = [{3}] 关联)\r\n" +
                    "【Excel公式】{4}\r\n" +
                    "【等价SQL】\r\nSELECT t.*, s.`{0}`\r\nFROM `{5}` t\r\nLEFT JOIN `{1}` s ON t.`{2}` = s.`{3}`;",
                    rc.HeaderName, sourceWs.Name, tKey.HeaderName, sKey.HeaderName,
                    sampleFormula, targetWs.Name
                );
                AttachHoverLogicComment(hdrCell, hoverSql);
            }

            Excel.Range styledBlock = targetWs.Range[
                ExcelSheetRenderer.ToA1(tSchema.HeaderRow, nextAppendCol),
                ExcelSheetRenderer.ToA1(tSchema.DataEndRow, nextAppendCol + retCols.Count - 1)
            ];
            styledBlock.Font.Name = "Microsoft YaHei UI";
            styledBlock.Font.Size = 10;
            styledBlock.Borders.LineStyle = Excel.XlLineStyle.xlContinuous;
            styledBlock.Borders.Color = ColorTranslator.ToOle(Color.FromArgb(203, 213, 225));
            targetWs.Columns.AutoFit();
            ((Excel._Worksheet)targetWs).Activate();

            return string.Format("OK:JoinedCols={0}|Rows={1}|Target={2}", retCols.Count, rowCount, targetWs.Name);
        }

        public static void ShowCrossSheetLookupDialog(Excel.Workbook wb)
        {
            if (wb == null || wb.Worksheets.Count < 2)
            {
                MessageBox.Show("跨表匹配至少需要工作簿中存在 2 张工作表。\r\n提示：可点击【大岩AI -> 演练数据 -> 一键生成跨Sheet多表实战演练包】快速体验！", "跨表智能匹配");
                return;
            }

            Form dlg = new Form
            {
                Text = "大岩AI · 跨 Sheet 智能关联匹配向导 (免写 VLOOKUP / INDEX+MATCH)",
                Width = 520,
                Height = 460,
                StartPosition = FormStartPosition.CenterScreen,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                MaximizeBox = false,
                MinimizeBox = false,
                Font = new Font("Microsoft YaHei UI", 9f),
                BackColor = Color.White
            };

            Label l1 = new Label { Text = "1. 目标主表 (接收数据的工作表)：", Left = 18, Top = 16, Width = 220 };
            ComboBox cboTarget = new ComboBox { Left = 18, Top = 38, Width = 225, DropDownStyle = ComboBoxStyle.DropDownList };
            Label l2 = new Label { Text = "主表关联键列：", Left = 260, Top = 16, Width = 220 };
            ComboBox cboTargetKey = new ComboBox { Left = 260, Top = 38, Width = 225, DropDownStyle = ComboBoxStyle.DropDownList };

            Label l3 = new Label { Text = "2. 数据源维表 (提供数据的另一张 Sheet)：", Left = 18, Top = 76, Width = 240 };
            ComboBox cboSource = new ComboBox { Left = 18, Top = 98, Width = 225, DropDownStyle = ComboBoxStyle.DropDownList };
            Label l4 = new Label { Text = "源表匹配键列：", Left = 260, Top = 76, Width = 220 };
            ComboBox cboSourceKey = new ComboBox { Left = 260, Top = 98, Width = 225, DropDownStyle = ComboBoxStyle.DropDownList };

            Label l5 = new Label { Text = "3. 勾选要跨表拉取过来的字段列（支持一次拉取多列，不受左右顺序限制）：", Left = 18, Top = 136, Width = 465 };
            CheckedListBox chkCols = new CheckedListBox { Left = 18, Top = 158, Width = 467, Height = 165, CheckOnClick = true };

            CheckBox chkFormula = new CheckBox
            {
                Text = "写入动态 INDEX+MATCH 跨表公式（勾选后源表改数据会自动联动更新；不勾选则写入静态值）",
                Left = 18,
                Top = 334,
                Width = 475,
                Checked = true
            };

            string activeName = wb.Application.ActiveSheet is Excel.Worksheet ? ((Excel.Worksheet)wb.Application.ActiveSheet).Name : "";
            foreach (Excel.Worksheet ws in wb.Worksheets)
            {
                cboTarget.Items.Add(ws.Name);
                cboSource.Items.Add(ws.Name);
            }

            cboTarget.SelectedIndexChanged += delegate
            {
                cboTargetKey.Items.Clear();
                SheetSchemaInfo sc = InspectSheetSchema(FindSheet(wb, Convert.ToString(cboTarget.SelectedItem)));
                if (sc != null)
                {
                    for (int i = 0; i < sc.Columns.Count; i++) cboTargetKey.Items.Add(sc.Columns[i].HeaderName);
                    if (cboTargetKey.Items.Count > 0) cboTargetKey.SelectedIndex = 0;
                }
            };

            cboSource.SelectedIndexChanged += delegate
            {
                cboSourceKey.Items.Clear();
                chkCols.Items.Clear();
                SheetSchemaInfo sc = InspectSheetSchema(FindSheet(wb, Convert.ToString(cboSource.SelectedItem)));
                if (sc != null)
                {
                    for (int i = 0; i < sc.Columns.Count; i++)
                    {
                        cboSourceKey.Items.Add(sc.Columns[i].HeaderName);
                        chkCols.Items.Add(sc.Columns[i].HeaderName, i > 0);
                    }
                    if (cboSourceKey.Items.Count > 0) cboSourceKey.SelectedIndex = 0;
                }
                // Auto-match same column header name between Target and Source!
                for (int i = 0; i < cboTargetKey.Items.Count; i++)
                {
                    string tk = Convert.ToString(cboTargetKey.Items[i]);
                    if (cboSourceKey.Items.Contains(tk))
                    {
                        cboTargetKey.SelectedIndex = i;
                        cboSourceKey.SelectedItem = tk;
                        int idxInChk = chkCols.Items.IndexOf(tk);
                        if (idxInChk >= 0) chkCols.SetItemChecked(idxInChk, false);
                        break;
                    }
                }
            };

            if (cboTarget.Items.Contains(activeName)) cboTarget.SelectedItem = activeName;
            else cboTarget.SelectedIndex = 0;
            cboSource.SelectedIndex = cboTarget.SelectedIndex == 0 ? 1 : 0;

            Button btnOk = new Button { Text = "立即执行跨表匹配", DialogResult = DialogResult.OK, Left = 285, Top = 372, Width = 125, Height = 34, BackColor = Color.FromArgb(24, 90, 189), ForeColor = Color.White, FlatStyle = FlatStyle.Flat };
            Button btnCancel = new Button { Text = "取消", DialogResult = DialogResult.Cancel, Left = 416, Top = 372, Width = 69, Height = 34 };
            dlg.Controls.AddRange(new Control[] { l1, cboTarget, l2, cboTargetKey, l3, cboSource, l4, cboSourceKey, l5, chkCols, chkFormula, btnOk, btnCancel });

            if (dlg.ShowDialog() == DialogResult.OK)
            {
                List<string> picked = new List<string>();
                foreach (object item in chkCols.CheckedItems) picked.Add(Convert.ToString(item));
                string res = ExecuteCrossSheetLookup(
                    wb,
                    Convert.ToString(cboTarget.SelectedItem),
                    Convert.ToString(cboTargetKey.SelectedItem),
                    Convert.ToString(cboSource.SelectedItem),
                    Convert.ToString(cboSourceKey.SelectedItem),
                    string.Join(",", picked.ToArray()),
                    chkFormula.Checked
                );
                if (res.StartsWith("ERROR:"))
                    MessageBox.Show(res.Substring(6), "跨表匹配提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        #endregion

        #region 3. Cross-Sheet Multi-Table Consolidation (Header-Aligned UNION ALL)

        public static string ConsolidateMultipleSheets(
            Excel.Workbook wb,
            List<string> sheetNames,
            string outputSheetName,
            out Excel.Worksheet consolidatedSheet
        )
        {
            consolidatedSheet = null;
            if (wb == null || sheetNames == null || sheetNames.Count == 0) return "ERROR:未选择要合并的工作表。";

            List<string> unifiedHeaders = new List<string>();
            unifiedHeaders.Add("来源工作表");
            HashSet<string> headerSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            headerSet.Add("来源工作表");

            List<Dictionary<string, object>> mergedRows = new List<Dictionary<string, object>>();
            int strippedTotals = 0;

            for (int s = 0; s < sheetNames.Count; s++)
            {
                Excel.Worksheet ws = FindSheet(wb, sheetNames[s]);
                if (ws == null) continue;
                SheetSchemaInfo sc = InspectSheetSchema(ws);
                if (sc == null || sc.Columns.Count == 0) continue;

                for (int c = 0; c < sc.Columns.Count; c++)
                {
                    if (!headerSet.Contains(sc.Columns[c].HeaderName))
                    {
                        headerSet.Add(sc.Columns[c].HeaderName);
                        unifiedHeaders.Add(sc.Columns[c].HeaderName);
                    }
                }

                Excel.Range used = ws.UsedRange;
                int maxRow = used.Row + used.Rows.Count - 1;
                for (int r = sc.HeaderRow + 1; r <= maxRow; r++)
                {
                    Dictionary<string, object> rowMap = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
                    rowMap["来源工作表"] = ws.Name;
                    bool anyNonEmpty = false;
                    string firstNonEmpty = "";
                    for (int c = 0; c < sc.Columns.Count; c++)
                    {
                        object val = ((Excel.Range)ws.Cells[r, sc.Columns[c].ColIndex]).Value2;
                        string sv = val != null ? Convert.ToString(val).Trim() : "";
                        if (sv.Length > 0)
                        {
                            anyNonEmpty = true;
                            if (firstNonEmpty.Length == 0) firstNonEmpty = sv;
                        }
                        rowMap[sc.Columns[c].HeaderName] = val;
                    }
                    if (!anyNonEmpty) continue;
                    if (SummaryRowWordRe.IsMatch(firstNonEmpty))
                    {
                        strippedTotals++;
                        continue;
                    }
                    mergedRows.Add(rowMap);
                }
            }

            if (mergedRows.Count == 0) return "ERROR:所选工作表没有可合并的有效数据行。";
            NotifyBeforeMutation("多Sheet合并总表", false);

            Excel.Worksheet outWs = FindOrCreateSheet(wb, string.IsNullOrEmpty(outputSheetName) ? "跨表合并总表" : outputSheetName);
            int totalR = 1 + mergedRows.Count;
            int totalC = unifiedHeaders.Count;
            object[,] outMat = new object[totalR, totalC];

            for (int c = 0; c < totalC; c++) outMat[0, c] = unifiedHeaders[c];
            for (int r = 0; r < mergedRows.Count; r++)
            {
                Dictionary<string, object> rm = mergedRows[r];
                for (int c = 0; c < totalC; c++)
                {
                    object v;
                    outMat[r + 1, c] = rm.TryGetValue(unifiedHeaders[c], out v) ? v : "";
                }
            }

            Excel.Range outRange = outWs.Range["A1", ExcelSheetRenderer.ToA1(totalR, totalC)];
            outRange.Value2 = outMat;
            StyleSimpleSheet(outWs, 1, totalR, totalC);

            // Attach UNION ALL lineage hover comment on headers
            string unionSql = "SELECT '" + string.Join("' AS 来源工作表, * FROM ... UNION ALL SELECT '", sheetNames.ToArray()) + "' AS 来源工作表, * ...";
            for (int c = 0; c < Math.Min(totalC, 30); c++)
            {
                AttachHoverLogicComment(
                    (Excel.Range)outWs.Cells[1, c + 1],
                    string.Format(
                        "【字段】{0} (跨Sheet智能对齐合并列)\r\n【合并源表】{1}\r\n【治理规则】按表头列名自动对齐异构列顺序，已剔除各分表手工“合计”行 {2} 行\r\n【等价SQL】\r\n{3}",
                        unifiedHeaders[c], string.Join(" + ", sheetNames.ToArray()), strippedTotals, unionSql
                    )
                );
            }

            ((Excel._Worksheet)outWs).Activate();
            consolidatedSheet = outWs;
            return string.Format("OK:Sheet={0}|MergedRows={1}|Cols={2}|StrippedSummary={3}", outWs.Name, mergedRows.Count, totalC, strippedTotals);
        }

        public static Excel.Worksheet ShowMultiSheetMergeDialog(Excel.Workbook wb, out bool bindToOlap)
        {
            bindToOlap = false;
            if (wb == null || wb.Worksheets.Count < 2)
            {
                MessageBox.Show("当前工作簿少于 2 张工作表，可先点击【演练与配置 -> 一键生成跨Sheet多表实战演练包】。", "多Sheet合并总表");
                return null;
            }

            Form dlg = new Form
            {
                Text = "大岩AI · 多 Sheet 智能列名对齐合并向导",
                Width = 460,
                Height = 390,
                StartPosition = FormStartPosition.CenterScreen,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                MaximizeBox = false,
                MinimizeBox = false,
                Font = new Font("Microsoft YaHei UI", 9f),
                BackColor = Color.White
            };

            Label l1 = new Label { Text = "勾选需要纵向合并的分部/月度工作表（即使列顺序不同也会按列名自动对齐）：", Left = 16, Top = 14, Width = 415, Height = 34 };
            CheckedListBox chkSheets = new CheckedListBox { Left = 16, Top = 50, Width = 410, Height = 195, CheckOnClick = true };
            foreach (Excel.Worksheet ws in wb.Worksheets)
            {
                if (ws.Name.StartsWith("跨表") || ws.Name.StartsWith("工作簿总览") || ws.Name.StartsWith("AI洞察")) continue;
                bool defaultChk = ws.Name.IndexOf("分部") >= 0 || ws.Name.IndexOf("月报") >= 0;
                chkSheets.Items.Add(ws.Name, defaultChk);
            }
            if (chkSheets.CheckedItems.Count == 0)
            {
                for (int i = 0; i < chkSheets.Items.Count; i++) chkSheets.SetItemChecked(i, true);
            }

            CheckBox chkOlap = new CheckBox
            {
                Text = "合并完成后立即绑定生成【数棱多维交叉透视报表】",
                Left = 16,
                Top = 258,
                Width = 410,
                Checked = true
            };

            Button btnOk = new Button { Text = "一键合并工作表", DialogResult = DialogResult.OK, Left = 230, Top = 300, Width = 120, Height = 32, BackColor = Color.FromArgb(16, 124, 65), ForeColor = Color.White, FlatStyle = FlatStyle.Flat };
            Button btnCancel = new Button { Text = "取消", DialogResult = DialogResult.Cancel, Left = 358, Top = 300, Width = 68, Height = 32 };
            dlg.Controls.AddRange(new Control[] { l1, chkSheets, chkOlap, btnOk, btnCancel });

            if (dlg.ShowDialog() == DialogResult.OK && chkSheets.CheckedItems.Count >= 1)
            {
                List<string> names = new List<string>();
                foreach (object item in chkSheets.CheckedItems) names.Add(Convert.ToString(item));
                Excel.Worksheet mergedWs;
                string res = ConsolidateMultipleSheets(wb, names, "跨表合并总表", out mergedWs);
                if (res.StartsWith("ERROR:"))
                {
                    MessageBox.Show(res.Substring(6), "合并提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return null;
                }
                bindToOlap = chkOlap.Checked;
                return mergedWs;
            }
            return null;
        }

        #endregion

        #region 4. Cross-Sheet Two-Table Reconciliation (Variance & Missing Key Audit)

        public static string ReconcileTwoSheets(
            Excel.Workbook wb,
            string sheetAName,
            string sheetBName,
            string keyHeader,
            string measureHeader
        )
        {
            Excel.Worksheet wsA = FindSheet(wb, sheetAName);
            Excel.Worksheet wsB = FindSheet(wb, sheetBName);
            if (wsA == null || wsB == null) return "ERROR:未找到待核对的两张工作表。";

            SheetSchemaInfo scA = InspectSheetSchema(wsA);
            SheetSchemaInfo scB = InspectSheetSchema(wsB);
            if (scA == null || scB == null) return "ERROR:工作表缺少有效表头结构。";

            SheetColumnMeta keyA = scA.FindCol(keyHeader);
            SheetColumnMeta keyB = scB.FindCol(keyHeader);
            SheetColumnMeta valA = scA.FindCol(measureHeader);
            SheetColumnMeta valB = scB.FindCol(measureHeader);
            if (keyA == null || keyB == null || valA == null || valB == null)
                return "ERROR:在两张表中未同时找到指定的核对主键或金额列。";
            NotifyBeforeMutation("双Sheet差异对账核对", false);

            Dictionary<string, double> mapA = AggregateByKey(wsA, scA, keyA.ColIndex, valA.ColIndex);
            Dictionary<string, double> mapB = AggregateByKey(wsB, scB, keyB.ColIndex, valB.ColIndex);

            SortedSet<string> allKeys = new SortedSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (string k in mapA.Keys) allKeys.Add(k);
            foreach (string k in mapB.Keys) allKeys.Add(k);

            Excel.Worksheet repWs = FindOrCreateSheet(wb, "跨表对账核对报告");
            Excel.Range title = (Excel.Range)repWs.Cells[1, 1];
            title.Value2 = string.Format("大岩AI · 双表差异对账核对报告（[{0}] vs [{1}] · 按 {2} 核对 {3}）", wsA.Name, wsB.Name, keyHeader, measureHeader);
            title.Font.Bold = true;
            title.Font.Size = 12;
            title.Font.Color = ColorTranslator.ToOle(Color.FromArgb(24, 90, 189));

            int outRows = 1 + allKeys.Count;
            object[,] mat = new object[outRows, 5];
            mat[0, 0] = keyHeader;
            mat[0, 1] = wsA.Name + " (" + measureHeader + ")";
            mat[0, 2] = wsB.Name + " (" + measureHeader + ")";
            mat[0, 3] = "差异金额 (表A - 表B)";
            mat[0, 4] = "AI 对账结论";

            int rIdx = 1;
            int diffCount = 0;
            foreach (string k in allKeys)
            {
                bool inA = mapA.ContainsKey(k);
                bool inB = mapB.ContainsKey(k);
                double a = inA ? mapA[k] : 0.0;
                double b = inB ? mapB[k] : 0.0;
                double diff = Math.Round(a - b, 2);

                string status;
                if (inA && !inB) { status = "❌ 仅 [" + wsA.Name + "] 存在 (表B漏项)"; diffCount++; }
                else if (!inA && inB) { status = "❌ 仅 [" + wsB.Name + "] 存在 (表A漏项)"; diffCount++; }
                else if (Math.Abs(diff) > 0.01) { status = "⚠ 金额不一致 (差额 " + diff.ToString("N2") + ")"; diffCount++; }
                else { status = "✓ 完全一致"; }

                mat[rIdx, 0] = k;
                mat[rIdx, 1] = a;
                mat[rIdx, 2] = b;
                mat[rIdx, 3] = diff;
                mat[rIdx, 4] = status;
                rIdx++;
            }

            Excel.Range tbl = repWs.Range["A3", ExcelSheetRenderer.ToA1(2 + outRows, 5)];
            tbl.Value2 = mat;
            StyleSimpleSheet(repWs, 3, 2 + outRows, 5);
            if (allKeys.Count > 0)
            {
                repWs.Range["B4", "D" + (2 + outRows).ToString()].NumberFormat = "#,##0.00";
                for (int r = 4; r <= 2 + outRows; r++)
                {
                    string st = Convert.ToString(((Excel.Range)repWs.Cells[r, 5]).Value2 ?? "");
                    Excel.Range rowRange = repWs.Range["A" + r, "E" + r];
                    if (st.StartsWith("❌"))
                        rowRange.Interior.Color = ColorTranslator.ToOle(Color.FromArgb(254, 226, 226));
                    else if (st.StartsWith("⚠"))
                        rowRange.Interior.Color = ColorTranslator.ToOle(Color.FromArgb(254, 249, 195));
                    else
                        rowRange.Interior.Color = ColorTranslator.ToOle(Color.FromArgb(240, 253, 244));
                }
            }
            AttachHoverLogicComment(
                (Excel.Range)repWs.Cells[3, 4],
                string.Format(
                    "【字段】差异金额 (表A - 表B)\r\n【公式】=SUMIFS('{0}'!金额, '{0}'!主键, A4) - SUMIFS('{1}'!金额, '{1}'!主键, A4)\r\n【等价SQL】\r\nSELECT COALESCE(a.key, b.key), COALESCE(SUM(a.val),0) - COALESCE(SUM(b.val),0)\r\nFROM `{0}` a FULL OUTER JOIN `{1}` b ON a.`{2}` = b.`{2}`\r\nGROUP BY COALESCE(a.key, b.key);",
                    wsA.Name, wsB.Name, keyHeader
                )
            );

            repWs.Columns.AutoFit();
            ((Excel._Worksheet)repWs).Activate();
            return string.Format("OK:Sheet={0}|Keys={1}|Discrepancies={2}", repWs.Name, allKeys.Count, diffCount);
        }

        private static Dictionary<string, double> AggregateByKey(Excel.Worksheet ws, SheetSchemaInfo sc, int keyCol, int valCol)
        {
            Dictionary<string, double> map = new Dictionary<string, double>(StringComparer.OrdinalIgnoreCase);
            for (int r = sc.DataStartRow; r <= sc.DataEndRow; r++)
            {
                string k = Convert.ToString(((Excel.Range)ws.Cells[r, keyCol]).Value2 ?? "").Trim();
                if (k.Length == 0 || SummaryRowWordRe.IsMatch(k)) continue;
                object rawV = ((Excel.Range)ws.Cells[r, valCol]).Value2;
                double nv = OlapAndPlanningEngine.ToDouble(rawV);
                double prev = 0;
                map.TryGetValue(k, out prev);
                map[k] = prev + nv;
            }
            return map;
        }

        public static void ShowReconcileDialog(Excel.Workbook wb)
        {
            if (wb == null || wb.Worksheets.Count < 2)
            {
                MessageBox.Show("跨表对账至少需要工作簿内有 2 张工作表。", "双Sheet差异对账");
                return;
            }
            Form dlg = new Form
            {
                Text = "大岩AI · 双 Sheet 自动差异对账向导",
                Width = 450,
                Height = 310,
                StartPosition = FormStartPosition.CenterScreen,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                MaximizeBox = false,
                MinimizeBox = false,
                Font = new Font("Microsoft YaHei UI", 9f),
                BackColor = Color.White
            };

            Label lA = new Label { Text = "基准工作表 A：", Left = 18, Top = 18, Width = 180 };
            ComboBox cboA = new ComboBox { Left = 18, Top = 40, Width = 190, DropDownStyle = ComboBoxStyle.DropDownList };
            Label lB = new Label { Text = "对比工作表 B：", Left = 225, Top = 18, Width = 180 };
            ComboBox cboB = new ComboBox { Left = 225, Top = 40, Width = 190, DropDownStyle = ComboBoxStyle.DropDownList };

            Label lKey = new Label { Text = "对账维度/单号列名：", Left = 18, Top = 82, Width = 180 };
            ComboBox cboKey = new ComboBox { Left = 18, Top = 104, Width = 190, DropDownStyle = ComboBoxStyle.DropDown };
            Label lVal = new Label { Text = "核对数值/金额列名：", Left = 225, Top = 82, Width = 180 };
            ComboBox cboVal = new ComboBox { Left = 225, Top = 104, Width = 190, DropDownStyle = ComboBoxStyle.DropDown };

            foreach (Excel.Worksheet ws in wb.Worksheets)
            {
                cboA.Items.Add(ws.Name);
                cboB.Items.Add(ws.Name);
            }
            cboA.SelectedIndexChanged += delegate
            {
                cboKey.Items.Clear();
                cboVal.Items.Clear();
                SheetSchemaInfo sc = InspectSheetSchema(FindSheet(wb, Convert.ToString(cboA.SelectedItem)));
                if (sc != null)
                {
                    for (int i = 0; i < sc.Columns.Count; i++)
                    {
                        if (sc.Columns[i].IsMostlyNumeric) cboVal.Items.Add(sc.Columns[i].HeaderName);
                        else cboKey.Items.Add(sc.Columns[i].HeaderName);
                    }
                    if (cboKey.Items.Count > 0) cboKey.SelectedIndex = 0;
                    if (cboVal.Items.Count > 0) cboVal.SelectedIndex = 0;
                }
            };
            cboA.SelectedIndex = 0;
            cboB.SelectedIndex = Math.Min(1, cboB.Items.Count - 1);

            Button btnOk = new Button { Text = "开始核对并出报告", DialogResult = DialogResult.OK, Left = 205, Top = 205, Width = 130, Height = 34, BackColor = Color.FromArgb(24, 90, 189), ForeColor = Color.White, FlatStyle = FlatStyle.Flat };
            Button btnCancel = new Button { Text = "取消", DialogResult = DialogResult.Cancel, Left = 343, Top = 205, Width = 72, Height = 34 };
            dlg.Controls.AddRange(new Control[] { lA, cboA, lB, cboB, lKey, cboKey, lVal, cboVal, btnOk, btnCancel });

            if (dlg.ShowDialog() == DialogResult.OK)
            {
                string res = ReconcileTwoSheets(wb, Convert.ToString(cboA.SelectedItem), Convert.ToString(cboB.SelectedItem), cboKey.Text, cboVal.Text);
                if (res.StartsWith("ERROR:")) MessageBox.Show(res.Substring(6), "对账提示");
            }
        }

        #endregion

        #region 5. Workbook Interactive TOC & Cross-Sheet Navigation

        public static string GenerateWorkbookTocSheet(Excel.Workbook wb, Dictionary<string, SheetReportBinding> bindings)
        {
            if (wb == null) return "NO_WB";
            NotifyBeforeMutation("生成全工作簿目录总览页", false);
            List<Excel.Worksheet> sheets = new List<Excel.Worksheet>();
            foreach (Excel.Worksheet ws in wb.Worksheets)
            {
                if (ws.Name == "工作簿总览目录") continue;
                sheets.Add(ws);
            }

            Excel.Worksheet toc = FindOrCreateSheet(wb, "工作簿总览目录");
            try { toc.Move(wb.Worksheets[1], Type.Missing); } catch { }

            Excel.Range title = (Excel.Range)toc.Cells[1, 1];
            title.Value2 = string.Format("大岩AI · 全工作簿多 Sheet 导航与健康体检总览（共 {0} 张业务表）", sheets.Count);
            title.Font.Bold = true;
            title.Font.Size = 13;
            title.Font.Color = ColorTranslator.ToOle(Color.FromArgb(24, 90, 189));

            string[] hdrs = new string[] { "序号", "工作表名称", "有效行数", "有效列数", "公式单元格数", "公式报错数", "数棱模型状态", "一键跨表跳转" };
            for (int c = 0; c < hdrs.Length; c++)
            {
                ((Excel.Range)toc.Cells[3, c + 1]).Value2 = hdrs[c];
            }

            for (int i = 0; i < sheets.Count; i++)
            {
                Excel.Worksheet ws = sheets[i];
                Excel.Range used = ws.UsedRange;
                int rCnt = used != null ? used.Rows.Count : 0;
                int cCnt = used != null ? used.Columns.Count : 0;
                int fCnt = 0, errCnt = 0;
                CountSheetFormulasAndErrors(ws, out fCnt, out errCnt);

                bool isBound = bindings != null && bindings.ContainsKey(ws.Name) && bindings[ws.Name] != null && !bindings[ws.Name].IsPassiveDetailBinding;
                int row = 4 + i;
                ((Excel.Range)toc.Cells[row, 1]).Value2 = i + 1;
                ((Excel.Range)toc.Cells[row, 2]).Value2 = ws.Name;
                ((Excel.Range)toc.Cells[row, 3]).Value2 = rCnt;
                ((Excel.Range)toc.Cells[row, 4]).Value2 = cCnt;
                ((Excel.Range)toc.Cells[row, 5]).Value2 = fCnt;
                ((Excel.Range)toc.Cells[row, 6]).Value2 = errCnt;
                ((Excel.Range)toc.Cells[row, 7]).Value2 = isBound ? "✓ 动态多维绑定" : "普通Excel工作表";

                Excel.Range linkCell = (Excel.Range)toc.Cells[row, 8];
                linkCell.Formula = string.Format("=HYPERLINK(\"#{0}!A1\", \"点击跳转 ➔\")", EscapeExcelSheetRef(ws.Name));
                linkCell.Font.Color = ColorTranslator.ToOle(Color.FromArgb(24, 90, 189));
                linkCell.Font.Underline = Excel.XlUnderlineStyle.xlUnderlineStyleSingle;
            }

            StyleSimpleSheet(toc, 3, 3 + Math.Max(1, sheets.Count), 8);
            ((Excel._Worksheet)toc).Activate();
            return "OK:TOC_Sheets=" + sheets.Count;
        }

        private static void CountSheetFormulasAndErrors(Excel.Worksheet ws, out int formulaCount, out int errorCount)
        {
            formulaCount = 0;
            errorCount = 0;
            try
            {
                Excel.Range used = ws.UsedRange;
                if (used == null) return;
                int rMax = Math.Min(used.Rows.Count, 200);
                int cMax = Math.Min(used.Columns.Count, 30);
                for (int r = 1; r <= rMax; r++)
                {
                    for (int c = 1; c <= cMax; c++)
                    {
                        Excel.Range cell = (Excel.Range)used.Cells[r, c];
                        string f = Convert.ToString(cell.Formula ?? "");
                        if (f.StartsWith("=")) formulaCount++;
                        object v = cell.Value2;
                        if (v is int && ((int)v) < -2146826000) errorCount++;
                    }
                }
            }
            catch { }
        }

        #endregion

        #region 6. AI Formula Studio (Natural Language -> Formula, Explainer & Error Doctor)

        public static string CompileNaturalLanguageFormula(
            Excel.Workbook wb,
            Excel.Worksheet activeWs,
            string prompt,
            int targetRow,
            out string inferredHeaderTitle,
            out string explanation
        )
        {
            inferredHeaderTitle = "AI计算列";
            explanation = "";
            string p = (prompt ?? "").Trim();
            if (p.Length == 0 || activeWs == null) return "";

            SheetSchemaInfo cur = InspectSheetSchema(activeWs);
            int rowRef = cur != null && targetRow <= cur.HeaderRow ? cur.DataStartRow : Math.Max(2, targetRow);

            // 1. Check optional configured LLM API ONLY if user explicitly enabled it and offline rules don't directly match
            // First run deterministic high-precision AST compiler over live workbook schemas:

            // Pattern A: Cross-Sheet Lookup ("从[源表]按[键]匹配/查找/拉取[目标列]")
            if (wb != null && (p.IndexOf("匹配") >= 0 || p.IndexOf("查找") >= 0 || p.IndexOf("拉取") >= 0 || p.IndexOf("关联") >= 0 || p.IndexOf("vlookup", StringComparison.OrdinalIgnoreCase) >= 0))
            {
                foreach (Excel.Worksheet candWs in wb.Worksheets)
                {
                    if (candWs.Name == activeWs.Name) continue;
                    if (p.IndexOf(candWs.Name, StringComparison.OrdinalIgnoreCase) >= 0 || wb.Worksheets.Count == 2)
                    {
                        SheetSchemaInfo srcSc = InspectSheetSchema(candWs);
                        if (srcSc == null || cur == null) continue;

                        SheetColumnMeta retCol = null;
                        SheetColumnMeta sKey = null;
                        SheetColumnMeta tKey = null;

                        for (int i = 0; i < srcSc.Columns.Count; i++)
                        {
                            SheetColumnMeta sc = srcSc.Columns[i];
                            SheetColumnMeta sameInTarget = cur.FindCol(sc.HeaderName);
                            if (sameInTarget != null && sKey == null)
                            {
                                sKey = sc;
                                tKey = sameInTarget;
                            }
                            else if (p.IndexOf(sc.HeaderName, StringComparison.OrdinalIgnoreCase) >= 0)
                            {
                                retCol = sc;
                            }
                        }
                        if (retCol == null && srcSc.Columns.Count >= 2) retCol = srcSc.Columns[srcSc.Columns.Count - 1];
                        if (sKey != null && tKey != null && retCol != null)
                        {
                            inferredHeaderTitle = retCol.HeaderName;
                            string f = string.Format(
                                "=IFERROR(INDEX({0}!${1}${2}:${1}${3}, MATCH({4}{5}, {0}!${6}${2}:${6}${3}, 0)), \"\")",
                                EscapeExcelSheetRef(candWs.Name), retCol.ColLetter, srcSc.DataStartRow, srcSc.DataEndRow,
                                tKey.ColLetter, rowRef, sKey.ColLetter
                            );
                            explanation = string.Format("跨表精准匹配：用本表 [{0}]({1}{2}) 在工作表 [{3}] 的 [{4}] 列定位行号，并返回 [{5}] 列数值，未匹配时平滑返回空文本防 #N/A。",
                                tKey.HeaderName, tKey.ColLetter, rowRef, candWs.Name, sKey.HeaderName, retCol.HeaderName);
                            return f;
                        }
                    }
                }
            }

            // Pattern B: Conditional IF / Commission Tier ("如果[列]>10000按10%提成否则5%" or "如果[列A]>=[列B]显示达标否则未达标")
            if (cur != null && (p.IndexOf("如果") >= 0 || p.IndexOf("若") >= 0 || p.IndexOf("提成") >= 0 || p.IndexOf("达标") >= 0))
            {
                List<SheetColumnMeta> mentioned = FindMentionedColumns(cur, p);
                Match mPct = Regex.Match(p, @"(>=|<=|>|<|=|大于|小于|超过|满)\s*(\d+(?:\.\d+)?).*?(\d+(?:\.\d+)?)%.*?(\d+(?:\.\d+)?)%");
                if (mPct.Success && (mentioned.Count > 0 || cur.Columns.Count > 0))
                {
                    SheetColumnMeta targetCol = mentioned.Count > 0 ? mentioned[0] : FindFirstNumericCol(cur);
                    string op = NormalizeComparisonOp(mPct.Groups[1].Value);
                    string thresh = mPct.Groups[2].Value;
                    double r1 = double.Parse(mPct.Groups[3].Value, CultureInfo.InvariantCulture) / 100.0;
                    double r2 = double.Parse(mPct.Groups[4].Value, CultureInfo.InvariantCulture) / 100.0;
                    inferredHeaderTitle = "AI阶梯提成";
                    string cellRef = targetCol.ColLetter + rowRef;
                    explanation = string.Format("条件阶梯计算：当 [{0}]({1}) {2} {3} 时按 {4}% 计提，否则按 {5}% 计提。",
                        targetCol.HeaderName, cellRef, op, thresh, mPct.Groups[3].Value, mPct.Groups[4].Value);
                    return string.Format(CultureInfo.InvariantCulture, "=IF({0}{1}{2}, ROUND({0}*{3}, 2), ROUND({0}*{4}, 2))", cellRef, op, thresh, r1, r2);
                }

                if (mentioned.Count >= 2 && (p.IndexOf("达标") >= 0 || p.IndexOf("超支") >= 0))
                {
                    string cA = mentioned[0].ColLetter + rowRef;
                    string cB = mentioned[1].ColLetter + rowRef;
                    inferredHeaderTitle = "考核达成判定";
                    explanation = string.Format("双列对比判定：比较 [{0}]({1}) 与 [{2}]({3})。", mentioned[0].HeaderName, cA, mentioned[1].HeaderName, cB);
                    return string.Format("=IF({0}>={1}, \"✓ 达标\", \"⚠ 未达标\")", cA, cB);
                }
            }

            // Pattern C: Cross-Sheet or Same-Sheet SUMIFS / COUNTIFS ("汇总/统计 [表名] 中 [列]=xxx 的 [数值列] 总和")
            if (wb != null && (p.IndexOf("条件求和") >= 0 || p.IndexOf("sumifs", StringComparison.OrdinalIgnoreCase) >= 0 || (p.IndexOf("汇总") >= 0 && p.IndexOf("等于") >= 0)))
            {
                Excel.Worksheet srcWs = activeWs;
                foreach (Excel.Worksheet cand in wb.Worksheets)
                {
                    if (p.IndexOf(cand.Name, StringComparison.OrdinalIgnoreCase) >= 0) { srcWs = cand; break; }
                }
                SheetSchemaInfo sc = InspectSheetSchema(srcWs);
                if (sc != null)
                {
                    List<SheetColumnMeta> cols = FindMentionedColumns(sc, p);
                    Match eqMatch = Regex.Match(p, @"(?:等于|=|为)\s*[""'“「]?([\u4e00-\u9fa5A-Za-z0-9_-]+)[""'”」]?");
                    SheetColumnMeta sumCol = null, condCol = null;
                    for (int i = 0; i < cols.Count; i++)
                    {
                        if (cols[i].IsMostlyNumeric && sumCol == null) sumCol = cols[i];
                        else if (!cols[i].IsMostlyNumeric && condCol == null) condCol = cols[i];
                    }
                    if (sumCol == null) sumCol = FindFirstNumericCol(sc);
                    if (condCol == null && sc.Columns.Count > 0) condCol = sc.Columns[0];
                    if (sumCol != null && condCol != null && eqMatch.Success)
                    {
                        string prefix = srcWs.Name == activeWs.Name ? "" : (EscapeExcelSheetRef(srcWs.Name) + "!");
                        string crit = eqMatch.Groups[1].Value;
                        inferredHeaderTitle = crit + "_" + sumCol.HeaderName + "汇总";
                        explanation = string.Format("多条件聚合 SUMIFS：在 [{0}] 中筛选 [{1}]=\"{2}\" 并对 [{3}] 求和。", srcWs.Name, condCol.HeaderName, crit, sumCol.HeaderName);
                        return string.Format("=SUMIFS({0}${1}${2}:${1}${3}, {0}${4}${2}:${4}${3}, \"{5}\")",
                            prefix, sumCol.ColLetter, sc.DataStartRow, sc.DataEndRow, condCol.ColLetter, crit);
                    }
                }
            }

            // Pattern D: Two-column arithmetic (Multiply / Subtract / Variance Rate / Share % / Rank)
            if (cur != null)
            {
                List<SheetColumnMeta> cols = FindMentionedColumns(cur, p);
                if (cols.Count >= 2 && (p.IndexOf("乘") >= 0 || p.IndexOf("*") >= 0 || p.IndexOf("金额") >= 0))
                {
                    inferredHeaderTitle = "测算总金额";
                    explanation = string.Format("行内乘积运算：[{0}] × [{1}]。", cols[0].HeaderName, cols[1].HeaderName);
                    return string.Format("=ROUND({0}{2}*{1}{2}, 2)", cols[0].ColLetter, cols[1].ColLetter, rowRef);
                }
                if (cols.Count >= 2 && (p.IndexOf("偏差率") >= 0 || p.IndexOf("增长率") >= 0 || p.IndexOf("完成率") >= 0))
                {
                    inferredHeaderTitle = "偏差达成率";
                    explanation = string.Format("预实偏差率运算：([{0}] - [{1}]) ÷ |[{1}]|。", cols[0].HeaderName, cols[1].HeaderName);
                    return string.Format("=IFERROR(({0}{2}-{1}{2})/ABS({1}{2}), 0)", cols[0].ColLetter, cols[1].ColLetter, rowRef);
                }
                if (cols.Count >= 2 && (p.IndexOf("减") >= 0 || p.IndexOf("差额") >= 0 || p.IndexOf("毛利") >= 0))
                {
                    inferredHeaderTitle = cols[0].HeaderName + "-" + cols[1].HeaderName;
                    explanation = string.Format("行内差额运算：[{0}] - [{1}]。", cols[0].HeaderName, cols[1].HeaderName);
                    return string.Format("={0}{2}-{1}{2}", cols[0].ColLetter, cols[1].ColLetter, rowRef);
                }
                SheetColumnMeta numCol = cols.Count > 0 ? cols[0] : FindFirstNumericCol(cur);
                if (numCol != null && p.IndexOf("占比") >= 0)
                {
                    inferredHeaderTitle = numCol.HeaderName + "占比";
                    explanation = string.Format("列总计占比：当前行 [{0}] 除以整列之和。", numCol.HeaderName);
                    return string.Format("=IFERROR({0}{1}/SUM(${0}${2}:${0}${3}), 0)", numCol.ColLetter, rowRef, cur.DataStartRow, cur.DataEndRow);
                }
                if (numCol != null && p.IndexOf("排名") >= 0)
                {
                    inferredHeaderTitle = numCol.HeaderName + "排名";
                    explanation = string.Format("列内降序排名：使用 RANK 函数计算 [{0}] 名次。", numCol.HeaderName);
                    return string.Format("=RANK({0}{1}, ${0}${2}:${0}${3}, 0)", numCol.ColLetter, rowRef, cur.DataStartRow, cur.DataEndRow);
                }
            }

            // Optional External LLM Fallback if user configured API Key
            AiLlmConfig llm = LoadLlmConfig();
            if (llm != null && llm.Enabled && !string.IsNullOrEmpty(llm.ApiKey))
            {
                string llmFormula = CallOptionalLlmForFormula(wb, activeWs, p, rowRef, llm, out explanation);
                if (!string.IsNullOrEmpty(llmFormula)) return llmFormula;
            }

            // Default smart SUM fallback on first numeric column
            if (cur != null)
            {
                SheetColumnMeta nc = FindFirstNumericCol(cur);
                if (nc != null)
                {
                    inferredHeaderTitle = nc.HeaderName + "_汇总";
                    explanation = string.Format("整列汇总求和：对 [{0}] 数据区执行 SUM 求和。", nc.HeaderName);
                    return string.Format("=SUM({0}{1}:{0}{2})", nc.ColLetter, cur.DataStartRow, cur.DataEndRow);
                }
            }
            return "=SUM(A2:A10)";
        }

        public static string ApplyAiFormulaToWorksheet(
            Excel.Workbook wb,
            string naturalPrompt,
            string targetCellA1,
            bool fillDownColumn
        )
        {
            if (wb == null || wb.Application.ActiveSheet == null) return "ERROR:无活动工作表";
            Excel.Worksheet ws = (Excel.Worksheet)wb.Application.ActiveSheet;
            SheetSchemaInfo sc = InspectSheetSchema(ws);

            int destRow = 2, destCol = 1;
            if (!string.IsNullOrEmpty(targetCellA1))
            {
                Excel.Range tr = ws.Range[targetCellA1];
                destRow = tr.Row;
                destCol = tr.Column;
            }
            else if (sc != null && sc.Columns.Count > 0)
            {
                destRow = sc.DataStartRow;
                destCol = sc.Columns[sc.Columns.Count - 1].ColIndex + 1;
            }

            string hdrTitle, explain;
            string formula = CompileNaturalLanguageFormula(wb, ws, naturalPrompt, destRow, out hdrTitle, out explain);
            if (string.IsNullOrEmpty(formula)) return "ERROR:未能生成有效公式";
            NotifyBeforeMutation("自然语言生成公式", true);

            if (sc != null && fillDownColumn && destRow == sc.DataStartRow)
            {
                Excel.Range hc = (Excel.Range)ws.Cells[sc.HeaderRow, destCol];
                if (hc.Value2 == null || Convert.ToString(hc.Value2).Trim().Length == 0)
                {
                    hc.Value2 = hdrTitle;
                    hc.Font.Bold = true;
                    hc.Interior.Color = ColorTranslator.ToOle(Color.FromArgb(237, 233, 254));
                    hc.Font.Color = ColorTranslator.ToOle(Color.FromArgb(91, 33, 182));
                }
                AttachHoverLogicComment(hc, string.Format("【字段】{0} (AI 自然语言生成公式列)\r\n【原始指令】{1}\r\n【Excel公式】{2}\r\n【逻辑解读】{3}", hdrTitle, naturalPrompt, formula, explain));
            }

            Excel.Range firstTarget = (Excel.Range)ws.Cells[destRow, destCol];
            firstTarget.Formula = formula;

            if (fillDownColumn && sc != null && sc.DataEndRow > destRow && destRow == sc.DataStartRow)
            {
                string colLet = ExcelSheetRenderer.ColIndexToLetters(destCol);
                Excel.Range fillRange = ws.Range[colLet + destRow, colLet + sc.DataEndRow];
                firstTarget.AutoFill(fillRange, Excel.XlAutoFillType.xlFillDefault);
                fillRange.Borders.LineStyle = Excel.XlLineStyle.xlContinuous;
                fillRange.Borders.Color = ColorTranslator.ToOle(Color.FromArgb(203, 213, 225));
            }
            ws.Columns.AutoFit();

            return string.Format("OK:Cell={0}|Formula={1}|Explain={2}", ExcelSheetRenderer.ToA1(destRow, destCol), formula, explain);
        }

        public static string ExplainFormulaInCell(Excel.Workbook wb, Excel.Range cell)
        {
            if (cell == null) return "请先选中包含公式的单元格。";
            string f = Convert.ToString(cell.Formula ?? "").Trim();
            if (!f.StartsWith("="))
            {
                return string.Format("单元格 {0} 当前为静态值「{1}」，不包含 Excel 公式。",
                    ExcelSheetRenderer.ToA1(cell.Row, cell.Column), Convert.ToString(cell.Value2 ?? ""));
            }

            List<string> parts = new List<string>();
            parts.Add("【目标单元格】 " + ((Excel.Worksheet)cell.Worksheet).Name + "!" + ExcelSheetRenderer.ToA1(cell.Row, cell.Column));
            parts.Add("【原始公式】   " + f);
            parts.Add("【计算结果】   " + Convert.ToString(cell.Text ?? cell.Value2 ?? ""));
            parts.Add("");
            parts.Add("=== 逐层语法与跨表引用拆解 ===");

            if (f.IndexOf("INDEX(", StringComparison.OrdinalIgnoreCase) >= 0 && f.IndexOf("MATCH(", StringComparison.OrdinalIgnoreCase) >= 0)
                parts.Add("• 结构类型：INDEX + MATCH 双向精准查找（不受 VLOOKUP 从左到右列顺序限制，性能更优）。");
            if (f.IndexOf("VLOOKUP(", StringComparison.OrdinalIgnoreCase) >= 0)
                parts.Add("• 结构类型：VLOOKUP 纵向首列匹配查找。");
            if (f.IndexOf("SUMIFS(", StringComparison.OrdinalIgnoreCase) >= 0)
                parts.Add("• 结构类型：SUMIFS 多条件联合切片求和。");
            if (f.IndexOf("IFERROR(", StringComparison.OrdinalIgnoreCase) >= 0)
                parts.Add("• 容错保护：外层包裹 IFERROR，当查找不到或除零时平滑返回兜底值，避免 #N/A 污染汇总。");
            if (f.IndexOf("IF(", StringComparison.OrdinalIgnoreCase) >= 0)
                parts.Add("• 逻辑分支：使用 IF 条件判断执行阶梯或达标分流计算。");

            MatchCollection crossRefs = Regex.Matches(f, @"'?([^'!()=,]+)'?!\$?([A-Z]+)\$?\d+(?::\$?([A-Z]+)\$?\d+)?");
            foreach (Match m in crossRefs)
            {
                string refSheet = m.Groups[1].Value.Replace("''", "'");
                string colA = m.Groups[2].Value;
                Excel.Worksheet rws = FindSheet(wb, refSheet);
                SheetSchemaInfo rsc = InspectSheetSchema(rws);
                SheetColumnMeta cm = rsc != null ? rsc.FindCol(colA) : null;
                parts.Add(string.Format("• 跨Sheet引用：指向工作表【{0}】第 {1} 列{2}",
                    refSheet, colA, cm != null ? ("（字段名：「" + cm.HeaderName + "」）") : ""));
            }

            return string.Join("\r\n", parts.ToArray());
        }

        public static string DiagnoseAndFixFormulaErrors(Excel.Workbook wb, bool autoWrapIfError)
        {
            if (wb == null) return "NO_WB";
            if (autoWrapIfError) NotifyBeforeMutation("公式报错自动修复", true);
            List<string> findings = new List<string>();
            int fixedCount = 0;

            foreach (Excel.Worksheet ws in wb.Worksheets)
            {
                Excel.Range used = ws.UsedRange;
                if (used == null) continue;
                int rMax = Math.Min(used.Rows.Count, 300);
                int cMax = Math.Min(used.Columns.Count, 35);
                for (int r = 1; r <= rMax; r++)
                {
                    for (int c = 1; c <= cMax; c++)
                    {
                        Excel.Range cell = (Excel.Range)used.Cells[r, c];
                        object v = cell.Value2;
                        if (!(v is int) || ((int)v) >= -2146826000) continue;

                        int errCode = (int)v;
                        string f = Convert.ToString(cell.Formula ?? "");
                        string a1 = ws.Name + "!" + ExcelSheetRenderer.ToA1(cell.Row, cell.Column);
                        string reason = DecodeExcelErrorCode(errCode);

                        if (autoWrapIfError && f.StartsWith("=") && f.IndexOf("IFERROR(", StringComparison.OrdinalIgnoreCase) < 0)
                        {
                            cell.Formula = "=IFERROR(" + f.Substring(1) + ", 0)";
                            fixedCount++;
                            findings.Add(string.Format("[已修复] {0} 原公式 {1} ➔ {2}", a1, f, reason));
                        }
                        else
                        {
                            findings.Add(string.Format("[报错] {0} 公式 {1} ➔ {2}", a1, f, reason));
                        }
                    }
                }
            }

            return string.Format("FOUND={0}|FIXED={1}|{2}",
                findings.Count, fixedCount,
                findings.Count > 0 ? string.Join(" ;; ", findings.ToArray()) : "全工作簿公式运行健康，零报错单元格！");
        }

        private static string DecodeExcelErrorCode(int cvErr)
        {
            switch (cvErr)
            {
                case -2146826246: return "#N/A (关联匹配键未找到，常见于跨表编码前后带空格或文本/数字格式不一致)";
                case -2146826281: return "#DIV/0! (分母为 0 或空单元格导致除零错误)";
                case -2146826273: return "#VALUE! (数学运算中混入了非数字文本字符串)";
                case -2146826265: return "#REF! (引用的目标 Sheet 或行列已被删除导致引用失效)";
                case -2146826259: return "#NAME? (函数名称拼写错误或当前 Excel 版本不支持该函数如 XLOOKUP)";
                default: return "公式计算异常 (" + cvErr + ")";
            }
        }

        public static void ShowAiFormulaDialog(Excel.Workbook wb)
        {
            if (wb == null || wb.Application.ActiveSheet == null) return;
            Excel.Worksheet ws = (Excel.Worksheet)wb.Application.ActiveSheet;
            SheetSchemaInfo sc = InspectSheetSchema(ws);
            string defCol = sc != null && sc.Columns.Count > 0
                ? ExcelSheetRenderer.ColIndexToLetters(sc.Columns[sc.Columns.Count - 1].ColIndex + 1) + sc.DataStartRow
                : "H2";

            Form dlg = new Form
            {
                Text = "大岩AI · AI 自然语言写公式 (支持跨 Sheet 引用与整列自动填充)",
                Width = 530,
                Height = 420,
                StartPosition = FormStartPosition.CenterScreen,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                MaximizeBox = false,
                MinimizeBox = false,
                Font = new Font("Microsoft YaHei UI", 9f),
                BackColor = Color.White
            };

            Label lPreset = new Label { Text = "快捷指令模板（点击填入，也可直接在下方输入任意自然语言需求）：", Left = 18, Top = 14, Width = 480 };
            ComboBox cboPreset = new ComboBox { Left = 18, Top = 36, Width = 475, DropDownStyle = ComboBoxStyle.DropDownList };
            cboPreset.Items.AddRange(new object[]
            {
                "从产品标准价目表按产品编码匹配标准单价",
                "计算签约数量乘以标准单价得出订单总金额",
                "如果实际销售额大于200000按10%提成否则5%",
                "如果实际销售额>=预算金额显示达标否则未达标",
                "计算实际销售额减预算金额的偏差率",
                "计算第一列数值占整列总计的占比",
                "计算数值列在当前表中的降序排名"
            });

            Label lPrompt = new Label { Text = "用中文描述您的计算或跨表取数逻辑：", Left = 18, Top = 72, Width = 350 };
            TextBox txtPrompt = new TextBox { Left = 18, Top = 94, Width = 475, Height = 56, Multiline = true };

            Label lCell = new Label { Text = "写入起始单元格：", Left = 18, Top = 162, Width = 115 };
            TextBox txtCell = new TextBox { Left = 135, Top = 159, Width = 90, Text = defCol };
            CheckBox chkFill = new CheckBox { Text = "自动向下批量填充整列并生成表头悬停解释", Left = 240, Top = 161, Width = 255, Checked = true };

            TextBox txtPreview = new TextBox
            {
                Left = 18,
                Top = 196,
                Width = 475,
                Height = 115,
                Multiline = true,
                ReadOnly = true,
                BackColor = Color.FromArgb(15, 23, 42),
                ForeColor = Color.FromArgb(167, 243, 208),
                Font = new Font("Consolas", 9f)
            };

            EventHandler updatePreview = delegate
            {
                string hTitle, exp;
                int r = sc != null ? sc.DataStartRow : 2;
                string f = CompileNaturalLanguageFormula(wb, ws, txtPrompt.Text, r, out hTitle, out exp);
                txtPreview.Text = "【建议列名】 " + hTitle + "\r\n【生成公式】 " + f + "\r\n【逻辑解读】 " + exp;
            };
            cboPreset.SelectedIndexChanged += delegate { txtPrompt.Text = Convert.ToString(cboPreset.SelectedItem); };
            txtPrompt.TextChanged += updatePreview;
            cboPreset.SelectedIndex = 0;

            Button btnOk = new Button { Text = "写入公式到工作表", DialogResult = DialogResult.OK, Left = 275, Top = 326, Width = 135, Height = 34, BackColor = Color.FromArgb(16, 124, 65), ForeColor = Color.White, FlatStyle = FlatStyle.Flat };
            Button btnCancel = new Button { Text = "取消", DialogResult = DialogResult.Cancel, Left = 418, Top = 326, Width = 75, Height = 34 };
            dlg.Controls.AddRange(new Control[] { lPreset, cboPreset, lPrompt, txtPrompt, lCell, txtCell, chkFill, txtPreview, btnOk, btnCancel });

            if (dlg.ShowDialog() == DialogResult.OK)
            {
                ApplyAiFormulaToWorksheet(wb, txtPrompt.Text, txtCell.Text.Trim(), chkFill.Checked);
            }
        }

        private static List<SheetColumnMeta> FindMentionedColumns(SheetSchemaInfo sc, string prompt)
        {
            List<SheetColumnMeta> list = new List<SheetColumnMeta>();
            if (sc == null || string.IsNullOrEmpty(prompt)) return list;
            for (int i = 0; i < sc.Columns.Count; i++)
            {
                if (prompt.IndexOf(sc.Columns[i].HeaderName, StringComparison.OrdinalIgnoreCase) >= 0)
                    list.Add(sc.Columns[i]);
            }
            return list;
        }

        private static SheetColumnMeta FindFirstNumericCol(SheetSchemaInfo sc)
        {
            if (sc == null) return null;
            for (int i = 0; i < sc.Columns.Count; i++)
            {
                if (sc.Columns[i].IsMostlyNumeric) return sc.Columns[i];
            }
            return sc.Columns.Count > 0 ? sc.Columns[sc.Columns.Count - 1] : null;
        }

        private static string NormalizeComparisonOp(string raw)
        {
            if (raw == "大于" || raw == "超过" || raw == ">") return ">";
            if (raw == "小于" || raw == "<") return "<";
            if (raw == "满" || raw == ">=") return ">=";
            if (raw == "<=") return "<=";
            return "=";
        }

        #endregion

        #region 7. AI Smart Clean, Regex Extract & Outlier Detection

        public static string OneClickSmartCleanActiveSheet(Excel.Worksheet ws)
        {
            SheetSchemaInfo sc = InspectSheetSchema(ws);
            if (sc == null) return "当前工作表无有效数据。";
            NotifyBeforeMutation("AI一键智能清洗", true);

            HashSet<string> seenRowHashes = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            int trimmedCells = 0, convertedNums = 0, removedDups = 0;

            for (int r = sc.DataEndRow; r >= sc.DataStartRow; r--)
            {
                List<string> rowSig = new List<string>();
                for (int c = 0; c < sc.Columns.Count; c++)
                {
                    Excel.Range cell = (Excel.Range)ws.Cells[r, sc.Columns[c].ColIndex];
                    if (Convert.ToString(cell.Formula ?? "").StartsWith("="))
                    {
                        rowSig.Add(Convert.ToString(cell.Value2 ?? ""));
                        continue;
                    }
                    string raw = Convert.ToString(cell.Value2 ?? "");
                    string cleaned = raw.Replace('\u00A0', ' ').Replace("　", " ").Trim();
                    if (cleaned != raw)
                    {
                        cell.Value2 = cleaned;
                        trimmedCells++;
                    }
                    double d; bool wd, ip;
                    if (sc.Columns[c].IsMostlyNumeric && !(cell.Value2 is double) && DataProvidersAndGovernance.TryParseExcelNumber(cleaned, out d, out wd, out ip))
                    {
                        cell.Value2 = d;
                        convertedNums++;
                    }
                    rowSig.Add(cleaned);
                }

                string sig = string.Join("|~|", rowSig.ToArray());
                if (seenRowHashes.Contains(sig))
                {
                    ((Excel.Range)ws.Rows[r]).Delete(Excel.XlDeleteShiftDirection.xlShiftUp);
                    removedDups++;
                }
                else
                {
                    seenRowHashes.Add(sig);
                }
            }
            ws.Columns.AutoFit();
            return string.Format("AI 一键清洗完成：去除完全重复行 {0} 行，清理不可见首尾空格 {1} 处，标准化文本型数字 {2} 处。", removedDups, trimmedCells, convertedNums);
        }

        public static string ExtractPatternFromColumn(Excel.Worksheet ws, string sourceColHeader, string extractKind)
        {
            SheetSchemaInfo sc = InspectSheetSchema(ws);
            if (sc == null) return "ERROR:无数据";
            SheetColumnMeta srcCol = sc.FindCol(sourceColHeader) ?? (sc.Columns.Count > 0 ? sc.Columns[sc.Columns.Count - 1] : null);
            if (srcCol == null) return "ERROR:未找到源列";
            NotifyBeforeMutation("智能正则提取新列", true);

            int newCol = sc.Columns[sc.Columns.Count - 1].ColIndex + 1;
            Excel.Range hc = (Excel.Range)ws.Cells[sc.HeaderRow, newCol];
            hc.Value2 = "提取_" + extractKind;
            hc.Font.Bold = true;
            hc.Interior.Color = ColorTranslator.ToOle(Color.FromArgb(219, 234, 254));
            if (extractKind == "手机号")
            {
                ws.Range[ExcelSheetRenderer.ToA1(sc.DataStartRow, newCol), ExcelSheetRenderer.ToA1(sc.DataEndRow, newCol)].NumberFormat = "@";
            }

            int hitCount = 0;
            for (int r = sc.DataStartRow; r <= sc.DataEndRow; r++)
            {
                string raw = Convert.ToString(((Excel.Range)ws.Cells[r, srcCol.ColIndex]).Value2 ?? "");
                string extVal = ExtractByKind(raw, extractKind);
                if (!string.IsNullOrEmpty(extVal)) hitCount++;
                ((Excel.Range)ws.Cells[r, newCol]).Value2 = extVal;
            }
            AttachHoverLogicComment(hc, string.Format("【字段】提取_{0}\r\n【来源】从列 [{1}] 智能正则提取\r\n【命中记录】{2} 条", extractKind, srcCol.HeaderName, hitCount));
            ws.Columns.AutoFit();
            return string.Format("OK:Extracted={0}|Hits={1}", extractKind, hitCount);
        }

        private static string ExtractByKind(string s, string kind)
        {
            if (string.IsNullOrEmpty(s)) return "";
            Match m;
            if (kind == "手机号") { m = Regex.Match(s, @"1[3-9]\d{9}"); return m.Success ? m.Value : ""; }
            if (kind == "邮箱") { m = Regex.Match(s, @"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}"); return m.Success ? m.Value : ""; }
            if (kind == "括号内容") { m = Regex.Match(s, @"[\(（]([^\)）]+)[\)）]"); return m.Success ? m.Groups[1].Value : ""; }
            if (kind == "日期") { m = Regex.Match(s, @"\d{4}[-/年]\d{1,2}[-/月]\d{1,2}日?"); return m.Success ? m.Value : ""; }
            if (kind == "金额数字") { m = Regex.Match(s, @"-?\d+(?:,\d{3})*(?:\.\d+)?"); return m.Success ? m.Value.Replace(",", "") : ""; }
            m = Regex.Match(s, @"([\u4e00-\u9fa5]{2,3}(?:省|市|自治区|大区))");
            return m.Success ? m.Groups[1].Value : "";
        }

        public static void ShowExtractColumnDialog(Excel.Worksheet ws)
        {
            SheetSchemaInfo sc = InspectSheetSchema(ws);
            if (sc == null || sc.Columns.Count == 0) return;

            Form dlg = new Form
            {
                Text = "大岩AI · 从文本列智能提取结构化字段",
                Width = 400,
                Height = 235,
                StartPosition = FormStartPosition.CenterScreen,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                MaximizeBox = false,
                MinimizeBox = false,
                Font = new Font("Microsoft YaHei UI", 9f),
                BackColor = Color.White
            };
            Label l1 = new Label { Text = "选择待提取的源文本列：", Left = 18, Top = 18, Width = 200 };
            ComboBox cboCol = new ComboBox { Left = 18, Top = 40, Width = 345, DropDownStyle = ComboBoxStyle.DropDownList };
            for (int i = 0; i < sc.Columns.Count; i++) cboCol.Items.Add(sc.Columns[i].HeaderName);
            cboCol.SelectedIndex = sc.Columns.Count - 1;

            Label l2 = new Label { Text = "选择提取目标类型：", Left = 18, Top = 78, Width = 200 };
            ComboBox cboKind = new ComboBox { Left = 18, Top = 100, Width = 345, DropDownStyle = ComboBoxStyle.DropDownList };
            cboKind.Items.AddRange(new object[] { "手机号", "邮箱", "括号内容", "省市地区", "日期", "金额数字" });
            cboKind.SelectedIndex = 0;

            Button btnOk = new Button { Text = "立即提取新列", DialogResult = DialogResult.OK, Left = 185, Top = 148, Width = 105, Height = 32, BackColor = Color.FromArgb(24, 90, 189), ForeColor = Color.White, FlatStyle = FlatStyle.Flat };
            Button btnCancel = new Button { Text = "取消", DialogResult = DialogResult.Cancel, Left = 298, Top = 148, Width = 65, Height = 32 };
            dlg.Controls.AddRange(new Control[] { l1, cboCol, l2, cboKind, btnOk, btnCancel });

            if (dlg.ShowDialog() == DialogResult.OK)
            {
                ExtractPatternFromColumn(ws, Convert.ToString(cboCol.SelectedItem), Convert.ToString(cboKind.SelectedItem));
            }
        }

        public static string DetectAndHighlightOutliersOnActiveSheet(Excel.Worksheet ws)
        {
            SheetSchemaInfo sc = InspectSheetSchema(ws);
            if (sc == null) return "无有效数据区域。";
            NotifyBeforeMutation("异常波动检测标红", true);

            int flagged = 0;
            for (int c = 0; c < sc.Columns.Count; c++)
            {
                if (!sc.Columns[c].IsMostlyNumeric) continue;
                List<double> vals = new List<double>();
                for (int r = sc.DataStartRow; r <= sc.DataEndRow; r++)
                {
                    vals.Add(OlapAndPlanningEngine.ToDouble(((Excel.Range)ws.Cells[r, sc.Columns[c].ColIndex]).Value2));
                }
                if (vals.Count < 4) continue;
                List<double> sorted = new List<double>(vals);
                sorted.Sort();
                double q1 = sorted[sorted.Count / 4];
                double q3 = sorted[(sorted.Count * 3) / 4];
                double iqr = Math.Max(1e-6, q3 - q1);
                double upperFence = q3 + 1.5 * iqr;
                double lowerFence = q1 - 1.5 * iqr;

                for (int r = sc.DataStartRow; r <= sc.DataEndRow; r++)
                {
                    double v = OlapAndPlanningEngine.ToDouble(((Excel.Range)ws.Cells[r, sc.Columns[c].ColIndex]).Value2);
                    if (v > upperFence || v < lowerFence || v < 0)
                    {
                        Excel.Range cell = (Excel.Range)ws.Cells[r, sc.Columns[c].ColIndex];
                        cell.Interior.Color = ColorTranslator.ToOle(Color.FromArgb(254, 226, 226));
                        cell.Font.Color = ColorTranslator.ToOle(Color.FromArgb(185, 28, 28));
                        cell.Font.Bold = true;
                        flagged++;
                    }
                }
            }
            return string.Format("AI 异常检测完成：基于四分位距 (IQR) 与负值规则共标红预警 {0} 处异常数据点。", flagged);
        }

        #endregion

        #region 8. AI Executive Insight Dashboard + Native Excel ChartObjects

        public static string GenerateAiExecutiveInsightDashboard(Excel.Workbook wb)
        {
            if (wb == null || wb.Application.ActiveSheet == null) return "ERROR:无活动工作表";
            Excel.Worksheet srcWs = (Excel.Worksheet)wb.Application.ActiveSheet;
            SheetSchemaInfo sc = InspectSheetSchema(srcWs);
            if (sc == null || sc.Columns.Count == 0) return "ERROR:当前表为空";

            SheetColumnMeta dimCol = null;
            SheetColumnMeta numCol = null;
            for (int i = 0; i < sc.Columns.Count; i++)
            {
                if (!sc.Columns[i].IsMostlyNumeric && dimCol == null) dimCol = sc.Columns[i];
                if (sc.Columns[i].IsMostlyNumeric && numCol == null) numCol = sc.Columns[i];
            }
            if (dimCol == null) dimCol = sc.Columns[0];
            if (numCol == null) numCol = sc.Columns[sc.Columns.Count - 1];

            Dictionary<string, double> grouped = AggregateByKey(srcWs, sc, dimCol.ColIndex, numCol.ColIndex);
            List<KeyValuePair<string, double>> ranked = new List<KeyValuePair<string, double>>(grouped);
            ranked.Sort(delegate(KeyValuePair<string, double> a, KeyValuePair<string, double> b) { return b.Value.CompareTo(a.Value); });
            if (ranked.Count == 0) return "ERROR:未提取到有效数值分组";
            NotifyBeforeMutation("生成AI洞察报告", false);

            double grandTotal = 0;
            for (int i = 0; i < ranked.Count; i++) grandTotal += ranked[i].Value;
            double avgVal = grandTotal / ranked.Count;
            double top3Sum = 0;
            for (int i = 0; i < Math.Min(3, ranked.Count); i++) top3Sum += ranked[i].Value;
            double cr3 = Math.Abs(grandTotal) > 1e-9 ? (top3Sum / grandTotal) * 100.0 : 0.0;

            Excel.Worksheet dash = FindOrCreateSheet(wb, "AI洞察看板_" + TruncateShort(srcWs.Name, 8));
            Excel.Range title = (Excel.Range)dash.Cells[1, 1];
            title.Value2 = string.Format("大岩AI · 管理层经营洞察与可视化报告（源表：{0}）", srcWs.Name);
            title.Font.Size = 14;
            title.Font.Bold = true;
            title.Font.Color = ColorTranslator.ToOle(Color.FromArgb(91, 33, 182));

            // KPI Cards in Row 3..4
            string[,] kpis = new string[,]
            {
                { "指标总规模 (" + numCol.HeaderName + ")", grandTotal.ToString("N2"), "维度分组均值", avgVal.ToString("N2") },
                { "Top 1 冠军贡献 (" + ranked[0].Key + ")", ranked[0].Value.ToString("N2"), "CR3 前三集中度", cr3.ToString("F1") + "%" }
            };
            dash.Range["A3:D4"].Value2 = kpis;
            dash.Range["A3:D4"].Interior.Color = ColorTranslator.ToOle(Color.FromArgb(245, 243, 255));
            dash.Range["A3:D4"].Borders.LineStyle = Excel.XlLineStyle.xlContinuous;
            dash.Range["B3:B4"].Font.Bold = true;
            dash.Range["D3:D4"].Font.Bold = true;

            // AI Executive Takeaways in Rows 6..9
            ((Excel.Range)dash.Cells[6, 1]).Value2 = "✦ AI 深度业务洞察结论：";
            ((Excel.Range)dash.Cells[6, 1]).Font.Bold = true;
            ((Excel.Range)dash.Cells[7, 1]).Value2 = string.Format("1. 【头部效应】按「{0}」维度统计，「{1}」位居第一（{2:N2}），前三大成员合计贡献占比达 {3:F1}%。",
                dimCol.HeaderName, ranked[0].Key, ranked[0].Value, cr3);
            ((Excel.Range)dash.Cells[8, 1]).Value2 = string.Format("2. 【尾部诊断】末位成员为「{0}」（{1:N2}），约为头部冠军的 {2:F1}%，建议重点排查区域/产品渗透短板。",
                ranked[ranked.Count - 1].Key, ranked[ranked.Count - 1].Value,
                Math.Abs(ranked[0].Value) > 1e-9 ? (ranked[ranked.Count - 1].Value / ranked[0].Value * 100.0) : 0.0);
            ((Excel.Range)dash.Cells[9, 1]).Value2 = string.Format("3. 【均值水位】全表共 {0} 个分组单元，平均水位为 {1:N2}，高于均值的核心增长单元共 {2} 个。",
                ranked.Count, avgVal, ranked.FindAll(delegate(KeyValuePair<string, double> x) { return x.Value >= avgVal; }).Count);

            // Ranked Summary Table starting at Row 11 (feeds the Native Excel Chart!)
            int takeN = Math.Min(ranked.Count, 12);
            object[,] tblMat = new object[takeN + 1, 3];
            tblMat[0, 0] = dimCol.HeaderName;
            tblMat[0, 1] = numCol.HeaderName;
            tblMat[0, 2] = "贡献占比";
            for (int i = 0; i < takeN; i++)
            {
                tblMat[i + 1, 0] = ranked[i].Key;
                tblMat[i + 1, 1] = Math.Round(ranked[i].Value, 2);
                tblMat[i + 1, 2] = Math.Abs(grandTotal) > 1e-9 ? ranked[i].Value / grandTotal : 0.0;
            }
            Excel.Range tblRange = dash.Range["A11", "C" + (11 + takeN).ToString()];
            tblRange.Value2 = tblMat;
            StyleSimpleSheet(dash, 11, 11 + takeN, 3);
            dash.Range["B12", "B" + (11 + takeN).ToString()].NumberFormat = "#,##0.00";
            dash.Range["C12", "C" + (11 + takeN).ToString()].NumberFormat = "0.0%";

            // Embed Real Native Excel Clustered Column Chart right next to the table!
            Excel.Range chartSource = dash.Range["A11", "B" + (11 + takeN).ToString()];
            CreateEmbeddedChart(dash, chartSource, 280, 155, 430, 250, srcWs.Name + " · " + dimCol.HeaderName + "对比分析");

            dash.Columns.AutoFit();
            ((Excel._Worksheet)dash).Activate();
            return string.Format("OK:InsightSheet={0}|Groups={1}|Top1={2}", dash.Name, ranked.Count, ranked[0].Key);
        }

        public static string InsertSmartChartOnActiveSheet(Excel.Worksheet ws)
        {
            SheetSchemaInfo sc = InspectSheetSchema(ws);
            if (sc == null || sc.Columns.Count < 2) return "ERROR:当前表至少需要1个维度列和1个数值列";
            NotifyBeforeMutation("插入智能可视化图表", true);
            int maxR = Math.Min(sc.DataEndRow, sc.DataStartRow + 14);
            Excel.Range src = ws.Range[
                ExcelSheetRenderer.ToA1(sc.HeaderRow, sc.Columns[0].ColIndex),
                ExcelSheetRenderer.ToA1(maxR, sc.Columns[Math.Min(2, sc.Columns.Count - 1)].ColIndex)
            ];
            CreateEmbeddedChart(ws, src, 360, 60, 440, 260, ws.Name + " · AI 智能可视化图表");
            return "OK:ChartInserted";
        }

        private static void CreateEmbeddedChart(Excel.Worksheet ws, Excel.Range srcRange, double left, double top, double width, double height, string chartTitle)
        {
            try
            {
                Excel.ChartObjects chartObjs = (Excel.ChartObjects)ws.ChartObjects(Type.Missing);
                Excel.ChartObject co = chartObjs.Add(left, top, width, height);
                Excel.Chart ch = co.Chart;
                ch.SetSourceData(srcRange, Excel.XlRowCol.xlColumns);
                ch.ChartType = Excel.XlChartType.xlColumnClustered;
                ch.HasTitle = true;
                ch.ChartTitle.Text = chartTitle;
            }
            catch { }
        }

        private static string TruncateShort(string s, int len)
        {
            string c = SanitizeSheetName(s);
            return c.Length > len ? c.Substring(0, len) : c;
        }

        #endregion

        #region 9. Optional LLM API Config & Unified Copilot Prompt Router

        private static string GetLlmConfigPath()
        {
            string dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "DatabaseAnalysisExcel");
            if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);
            return Path.Combine(dir, "ai_office_config.json");
        }

        private static readonly byte[] ConfigDpapiEntropy = Encoding.ASCII.GetBytes("DP_AI_CONFIG_V1_2026");

        private static string ProtectSecret(string plain)
        {
            if (string.IsNullOrEmpty(plain)) return "";
            if (plain.StartsWith("DPAPI_V1:", StringComparison.Ordinal)) return plain;
            try
            {
                byte[] enc = ProtectedData.Protect(Encoding.UTF8.GetBytes(plain), ConfigDpapiEntropy, DataProtectionScope.CurrentUser);
                return "DPAPI_V1:" + Convert.ToBase64String(enc);
            }
            catch
            {
                return plain;
            }
        }

        private static string UnprotectSecret(string stored)
        {
            if (string.IsNullOrEmpty(stored)) return "";
            if (!stored.StartsWith("DPAPI_V1:", StringComparison.Ordinal)) return stored;
            try
            {
                byte[] enc = Convert.FromBase64String(stored.Substring("DPAPI_V1:".Length));
                byte[] plain = ProtectedData.Unprotect(enc, ConfigDpapiEntropy, DataProtectionScope.CurrentUser);
                return Encoding.UTF8.GetString(plain);
            }
            catch
            {
                return "";
            }
        }

        private static void ApplyEnvSecretFallbacks(AiLlmConfig cfg)
        {
            if (cfg == null) return;
            if (string.IsNullOrEmpty((cfg.ApiKey ?? "").Trim()))
            {
                string envKey = Environment.GetEnvironmentVariable("DATAPRISM_GEMINI_API_KEY");
                if (string.IsNullOrEmpty(envKey)) envKey = Environment.GetEnvironmentVariable("GEMINI_API_KEY");
                if (!string.IsNullOrEmpty(envKey)) cfg.ApiKey = envKey.Trim();
            }
            if (string.IsNullOrEmpty((cfg.MysqlPassword ?? "").Trim()))
            {
                string envPwd = Environment.GetEnvironmentVariable("DATAPRISM_MYSQL_PASSWORD");
                if (!string.IsNullOrEmpty(envPwd)) cfg.MysqlPassword = envPwd;
            }
        }

        public static AiLlmConfig LoadLlmConfig()
        {
            string p = GetLlmConfigPath();
            if (!File.Exists(p))
            {
                AiLlmConfig defCfg = new AiLlmConfig();
                ApplyEnvSecretFallbacks(defCfg);
                return defCfg;
            }
            try
            {
                JavaScriptSerializer js = new JavaScriptSerializer();
                AiLlmConfig loaded = js.Deserialize<AiLlmConfig>(File.ReadAllText(p, Encoding.UTF8));
                if (loaded == null) loaded = new AiLlmConfig();
                loaded.ApiKey = UnprotectSecret(loaded.ApiKey);
                loaded.MysqlPassword = UnprotectSecret(loaded.MysqlPassword);
                if (string.IsNullOrEmpty(loaded.ProviderType)) loaded.ProviderType = "GEMINI_NATIVE";
                if (string.IsNullOrEmpty(loaded.ModelName)) loaded.ModelName = "gemini-3.6-flash";
                if (loaded.TimeoutSeconds <= 0) loaded.TimeoutSeconds = 35;
                if (string.IsNullOrEmpty(loaded.MysqlHost)) loaded.MysqlHost = "127.0.0.1";
                if (loaded.MysqlPort <= 0) loaded.MysqlPort = 3306;
                ApplyEnvSecretFallbacks(loaded);
                return loaded;
            }
            catch
            {
                AiLlmConfig fb = new AiLlmConfig();
                ApplyEnvSecretFallbacks(fb);
                return fb;
            }
        }

        public static void SaveLlmConfig(AiLlmConfig cfg)
        {
            if (cfg == null) return;
            JavaScriptSerializer js = new JavaScriptSerializer();
            AiLlmConfig copy = js.Deserialize<AiLlmConfig>(js.Serialize(cfg));
            if (copy == null) return;
            copy.ApiKey = ProtectSecret(cfg.ApiKey);
            copy.MysqlPassword = ProtectSecret(cfg.MysqlPassword);
            File.WriteAllText(GetLlmConfigPath(), js.Serialize(copy), Encoding.UTF8);
        }

        public static void ShowLlmConfigDialog()
        {
            GeminiExcelMysqlAgent.ShowApiAndMysqlSettingsDialog();
        }

        private static string CallOptionalLlmForFormula(Excel.Workbook wb, Excel.Worksheet activeWs, string prompt, int rowRef, AiLlmConfig cfg, out string explanation)
        {
            explanation = "";
            try
            {
                StringBuilder schemaSb = new StringBuilder();
                foreach (Excel.Worksheet ws in wb.Worksheets)
                {
                    SheetSchemaInfo sc = InspectSheetSchema(ws);
                    if (sc == null) continue;
                    List<string> cols = new List<string>();
                    for (int i = 0; i < sc.Columns.Count; i++) cols.Add(sc.Columns[i].ColLetter + "=" + sc.Columns[i].HeaderName);
                    schemaSb.AppendFormat("Sheet '{0}' (rows {1}..{2}): {3}; ", ws.Name, sc.DataStartRow, sc.DataEndRow, string.Join(", ", cols.ToArray()));
                }

                string sys = "You are an Excel formula expert. Return ONLY a single valid Excel formula starting with = for row " + rowRef + " on active sheet '" + activeWs.Name + "'. NEVER use XLOOKUP; always use INDEX/MATCH for cross-sheet lookups. Workbook schema: " + schemaSb.ToString();
                string usedMdl, err;
                string content = GeminiExcelMysqlAgent.CallLlmText(cfg, sys, prompt, false, out usedMdl, out err);
                if (string.IsNullOrEmpty(err) && !string.IsNullOrEmpty(content))
                {
                    content = content.Trim().Trim('`');
                    int eqIdx = content.IndexOf('=');
                    if (eqIdx >= 0)
                    {
                        string fLine = content.Substring(eqIdx).Split(new char[] { '\r', '\n' })[0].Trim();
                        explanation = "由在线模型 (" + usedMdl + ") 结合工作簿多表结构实时编译生成。";
                        return fLine;
                    }
                }
            }
            catch { }
            return "";
        }

        public static string RouteCopilotPrompt(
            Excel.Application app,
            Dictionary<string, SheetReportBinding> bindings,
            string userPrompt
        )
        {
            string p = (userPrompt ?? "").Trim();
            if (p.Length == 0) return "请输入您的自然语言指令，例如：「把华东分部月报和华南分部月报合并成总表」或「从产品标准价目表匹配标准单价」。";
            if (app == null) return "Excel 实例未就绪。";
            if (app.Workbooks.Count == 0) app.Workbooks.Add(Type.Missing);
            Excel.Workbook wb = app.ActiveWorkbook;
            Excel.Worksheet activeWs = (Excel.Worksheet)app.ActiveSheet;

            if (p.IndexOf("演练") >= 0 || p.IndexOf("示例") >= 0)
            {
                return "✓ 已生成跨 Sheet 演练数据：" + GenerateCrossSheetDemoWorkbook(app);
            }
            if (p.IndexOf("目录") >= 0 || p.IndexOf("导航") >= 0)
            {
                return "✓ 已生成全工作簿目录页：" + GenerateWorkbookTocSheet(wb, bindings);
            }
            if (p.IndexOf("合并") >= 0 && wb.Worksheets.Count >= 2)
            {
                List<string> candidates = new List<string>();
                foreach (Excel.Worksheet ws in wb.Worksheets)
                {
                    if (p.IndexOf(ws.Name, StringComparison.OrdinalIgnoreCase) >= 0)
                        candidates.Add(ws.Name);
                }
                if (candidates.Count == 0)
                {
                    foreach (Excel.Worksheet ws in wb.Worksheets)
                    {
                        if (ws.Name.IndexOf("分部") >= 0 || ws.Name.IndexOf("月报") >= 0) candidates.Add(ws.Name);
                    }
                }
                if (candidates.Count >= 2)
                {
                    Excel.Worksheet merged;
                    return "✓ 跨表智能合并完成：" + ConsolidateMultipleSheets(wb, candidates, "跨表合并总表", out merged);
                }
            }
            if (p.IndexOf("报错") >= 0 || p.IndexOf("诊断") >= 0 || p.IndexOf("#N/A", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                return "✓ 公式诊断结果：" + DiagnoseAndFixFormulaErrors(wb, p.IndexOf("修复") >= 0);
            }
            if (p.IndexOf("清洗") >= 0 || p.IndexOf("去重") >= 0)
            {
                return "✓ " + OneClickSmartCleanActiveSheet(activeWs);
            }
            if (p.IndexOf("异常") >= 0 || p.IndexOf("标红") >= 0)
            {
                return "✓ " + DetectAndHighlightOutliersOnActiveSheet(activeWs);
            }
            if (p.IndexOf("洞察") >= 0 || p.IndexOf("报告") >= 0 || p.IndexOf("图表") >= 0)
            {
                return "✓ 已自动生成经营洞察与原生图表看板：" + GenerateAiExecutiveInsightDashboard(wb);
            }

            // Default: compile & apply AI Formula onto active sheet!
            return "✓ AI 公式生成与填充完成：" + ApplyAiFormulaToWorksheet(wb, p, "", true);
        }

        #endregion
    }
}
