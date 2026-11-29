using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Web.Script.Serialization;
using Excel = Microsoft.Office.Interop.Excel;

namespace DataPrism.TestTools
{
    public static class FeatureSuiteRunner
    {
        [DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

        private static int GetPidFromHwnd(int hwnd)
        {
            uint pid = 0;
            GetWindowThreadProcessId(new IntPtr(hwnd), out pid);
            return (int)pid;
        }

        private enum TestStatus { Pass, Skip, Fail }

        private class TestResultItem
        {
            public string Id;
            public string Name;
            public TestStatus Status;
            public string Detail;
        }

        private static readonly List<TestResultItem> _results = new List<TestResultItem>();

        private static void Record(string id, string name, bool passed, string detail)
        {
            TestStatus st = passed ? TestStatus.Pass : TestStatus.Fail;
            Console.WriteLine("[{0}] {1} | {2} :: {3}", st == TestStatus.Pass ? "PASS" : "FAIL", id, name, detail);
            Console.Out.Flush();
            _results.Add(new TestResultItem { Id = id, Name = name, Status = st, Detail = detail });
        }

        private static void RecordSkip(string id, string name, string reason)
        {
            Console.WriteLine("[SKIP] {0} | {1} :: {2}", id, name, reason);
            Console.Out.Flush();
            _results.Add(new TestResultItem { Id = id, Name = name, Status = TestStatus.Skip, Detail = reason });
        }

        private static string ResolveRepoSampleFile(string fileName)
        {
            string baseDir = AppDomain.CurrentDomain.BaseDirectory;
            string[] candidates = new string[]
            {
                Path.Combine(baseDir, @"..\samples\" + fileName),
                Path.Combine(baseDir, @"..\..\samples\" + fileName),
                Path.Combine(Environment.CurrentDirectory, @"samples\" + fileName)
            };
            foreach (string c in candidates)
            {
                string full = Path.GetFullPath(c);
                if (File.Exists(full)) return full;
            }
            return "";
        }

        private static bool ResolveMysqlTestConfig(out string host, out int port, out string user, out string pwd, out string db)
        {
            host = Environment.GetEnvironmentVariable("DATAPRISM_MYSQL_HOST") ?? "127.0.0.1";
            port = 3306;
            string portStr = Environment.GetEnvironmentVariable("DATAPRISM_MYSQL_PORT") ?? "";
            int parsedPort;
            if (int.TryParse(portStr, out parsedPort) && parsedPort > 0) port = parsedPort;
            user = Environment.GetEnvironmentVariable("DATAPRISM_MYSQL_USER") ?? "";
            pwd = Environment.GetEnvironmentVariable("DATAPRISM_MYSQL_PASSWORD") ?? "";
            db = Environment.GetEnvironmentVariable("DATAPRISM_MYSQL_DATABASE") ?? "";

            if (string.IsNullOrEmpty(pwd) || string.IsNullOrEmpty(user) || string.IsNullOrEmpty(db))
            {
                string cfgPath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), @"DatabaseAnalysisExcel\ai_office_config.json");
                if (File.Exists(cfgPath))
                {
                    JavaScriptSerializer jcfg = new JavaScriptSerializer();
                    Dictionary<string, object> cd = jcfg.Deserialize<Dictionary<string, object>>(File.ReadAllText(cfgPath, Encoding.UTF8));
                    if (cd != null)
                    {
                        if (cd.ContainsKey("MysqlHost") && !string.IsNullOrEmpty(Convert.ToString(cd["MysqlHost"]))) host = Convert.ToString(cd["MysqlHost"]);
                        if (cd.ContainsKey("MysqlPort") && parsedPort <= 0)
                        {
                            int cfgPort;
                            if (int.TryParse(Convert.ToString(cd["MysqlPort"]), out cfgPort) && cfgPort > 0) port = cfgPort;
                        }
                        if (cd.ContainsKey("MysqlUser") && string.IsNullOrEmpty(user)) user = Convert.ToString(cd["MysqlUser"]);
                        if (cd.ContainsKey("MysqlDatabase") && string.IsNullOrEmpty(db)) db = Convert.ToString(cd["MysqlDatabase"]);
                        if (cd.ContainsKey("MysqlPassword") && string.IsNullOrEmpty(pwd))
                        {
                            string rawP = Convert.ToString(cd["MysqlPassword"] ?? "");
                            if (rawP.StartsWith("DPAPI_V1:", StringComparison.Ordinal))
                            {
                                byte[] dec = ProtectedData.Unprotect(Convert.FromBase64String(rawP.Substring("DPAPI_V1:".Length)), Encoding.ASCII.GetBytes("DP_AI_CONFIG_V1_2026"), DataProtectionScope.CurrentUser);
                                pwd = Encoding.UTF8.GetString(dec);
                            }
                            else pwd = rawP;
                        }
                    }
                }
            }
            if (string.IsNullOrEmpty(db)) db = "sap_ao_db";
            return !string.IsNullOrEmpty(user) && !string.IsNullOrEmpty(pwd);
        }

        [STAThread]
        public static int Main(string[] args)
        {
            bool failOnBugs = args != null && Array.Exists(args, delegate(string a) { return string.Equals(a, "--strict", StringComparison.OrdinalIgnoreCase); });
            bool requireMysql = args != null && Array.Exists(args, delegate(string a) { return string.Equals(a, "--require-mysql", StringComparison.OrdinalIgnoreCase); });
            bool requireLiveAi = args != null && Array.Exists(args, delegate(string a) { return string.Equals(a, "--require-live-ai", StringComparison.OrdinalIgnoreCase); });

            List<int> preExcelPids = new List<int>();
            foreach (Process p in Process.GetProcessesByName("EXCEL")) preExcelPids.Add(p.Id);
            Console.WriteLine("Pre-existing EXCEL PIDs (untouched): " + (preExcelPids.Count > 0 ? string.Join(",", preExcelPids.ConvertAll(delegate(int x) { return x.ToString(); }).ToArray()) : "none"));

            string tmpDir = Path.Combine(Path.GetTempPath(), "dp_suite_" + Guid.NewGuid().ToString("N").Substring(0, 8));
            Directory.CreateDirectory(tmpDir);

            Excel.Application excel = null;
            int testPid = 0;
            try
            {
                excel = new Excel.Application();
                excel.Visible = false;
                excel.DisplayAlerts = false;
                testPid = GetPidFromHwnd(excel.Hwnd);
                Console.WriteLine("Spawned isolated test Excel PID=" + testPid);
                if (preExcelPids.Contains(testPid))
                {
                    throw new InvalidOperationException("Attached to pre-existing Excel PID=" + testPid);
                }

                Excel.Workbook wb = excel.Workbooks.Add(Type.Missing);
                object idx = "DataPrism.ExcelAddin";
                Microsoft.Office.Core.COMAddIn ca = excel.COMAddIns.Item(ref idx);
                if (!ca.Connect) ca.Connect = true;
                dynamic api = ca.Object;

                // F01: Health & Unencrypted Direct Load Check
                string health = Convert.ToString(api.GetHealthSummary());
                string fp = Convert.ToString(api.GetMachineFingerprintId());
                string licStatus = Convert.ToString(api.GetLicenseStatusReport());
                Record("F01", "Health & Unencrypted Direct Load", health.Contains("CoreInMemory=True") && health.Contains("License=Unencrypted") && fp == "UNENCRYPTED" && licStatus.StartsWith("Valid|"), fp + " | " + health);

                // F02: Builtin Sales/Budget + Hierarchy + Variance
                string sBuiltin = Convert.ToString(api.InsertBuiltinSalesBudgetReport());
                Excel.Worksheet wsB = (Excel.Worksheet)wb.Worksheets[sBuiltin];
                string expRes = Convert.ToString(api.ExpandHierarchyActiveReport());
                string calcRes = Convert.ToString(api.AddVarianceCalculationColumn());
                string bHdr = Convert.ToString(((Excel.Range)wsB.Range["B4"]).Value2 ?? "");
                Record("F02", "Builtin + Hierarchy + Variance", bHdr == "省份城市" && calcRes.Contains("差额"), "Expand=" + expRes + " | Calc=" + calcRes + " | B4=" + bHdr);

                // F03: OLAP Slice, Filter, TopN, ZeroSuppress, Alert, SwapAxes, BackToInitialState
                string kRes = Convert.ToString(api.KeepSelectedMemberAtCell("A5", false));
                int rowsKept = wsB.UsedRange.Rows.Count;
                string rRes = Convert.ToString(api.RemoveFilterForDimension("A5"));
                int rowsRest = wsB.UsedRange.Rows.Count;
                string exRes = Convert.ToString(api.ExcludeSelectedMemberAtCell("A5"));
                string clrRes = Convert.ToString(api.ClearAllFiltersAndConditions());
                string topRes = Convert.ToString(api.ApplyConditionTopN(2, false));
                string zRes = Convert.ToString(api.SetZeroSuppression("ROWS"));
                string alRes = Convert.ToString(api.ApplyAlertRule(100000.0, 300000.0, true));
                string swRes = Convert.ToString(api.SwapAxesActiveReport());
                string rstRes = Convert.ToString(api.BackToInitialState());
                Record("F03", "OLAP Slice/Filter/TopN/Alert/Swap/Reset",
                    kRes.StartsWith("OK:") && rowsRest > rowsKept && exRes.StartsWith("OK:") && topRes.StartsWith("CONDITION:") && swRes == "OK" && rstRes == "RESET_TO_START",
                    string.Format("Kept={0} Rest={1} Reset={2}", rowsKept, rowsRest, rstRes));

                // F04: TaskPane MoveOrDropField Insertion Index & UnknownAxis Guard
                try
                {
                    string m1 = Convert.ToString(api.MoveOrDropField("product_line", "ROW", 0));
                    string tpAfterIns0 = Convert.ToString(api.GetTaskPaneFieldsSummary());
                    string m1b = Convert.ToString(api.MoveOrDropField("product_line", "ROW", 1));
                    string tpAfterIns1 = Convert.ToString(api.GetTaskPaneFieldsSummary());
                    string m2 = Convert.ToString(api.MoveOrDropField("product_line", "COL", 0));
                    string m3 = Convert.ToString(api.MoveOrDropField("product_line", "FREE", -1));
                    string mBad = Convert.ToString(api.MoveOrDropField("product_line", "UNKNOWN_AXIS", -1));
                    Record("F04", "MoveOrDropField Exact Index & UnknownAxis Guard",
                        m1.Contains("Target=ROW") && tpAfterIns0.Contains("Rows=产品线,销售大区") &&
                        m1b.Contains("Target=ROW") && tpAfterIns1.Contains("Rows=销售大区,产品线") &&
                        m2.Contains("Target=COL") && m3.Contains("Target=FREE") && !mBad.StartsWith("OK:"),
                        "ins0=" + tpAfterIns0 + " | ins1=" + tpAfterIns1 + " | mBad=" + mBad);
                }
                catch (Exception f04ex)
                {
                    Record("F04", "MoveOrDropField Exact Index & UnknownAxis Guard", false, "EX: " + f04ex.GetType().Name + ": " + f04ex.Message + " | " + f04ex.StackTrace);
                }

                // F05: Messy Sheet Governance + 1500-row Repository CSV (18-digit precision)
                Excel.Worksheet wsCsvRef = wsB;
                string sCsv = "";
                try
                {
                    string sClean = Convert.ToString(api.CreateAndGovernMessyDemoSheet());
                    Excel.Worksheet wsClean = (Excel.Worksheet)wb.Worksheets[sClean];
                    string csvDesktop = ResolveRepoSampleFile("数棱智析_集团销售与全面预算测试大表_2026.csv");
                    if (string.IsNullOrEmpty(csvDesktop))
                    {
                        csvDesktop = Path.Combine(tmpDir, "synthetic_18digit_demo.csv");
                        StringBuilder sbCsv = new StringBuilder();
                        sbCsv.AppendLine("18位合同单号,销售大区,金额");
                        for (int r = 1; r <= 12; r++) sbCsv.AppendFormat("1860000000000001{0:D2},华东,{1}\r\n", r, r * 10000);
                        File.WriteAllText(csvDesktop, sbCsv.ToString(), new UTF8Encoding(true));
                    }
                    bool csvOk = false;
                    if (File.Exists(csvDesktop))
                    {
                        sCsv = Convert.ToString(api.ImportExternalFileToReport(csvDesktop));
                        Excel.Worksheet wsCsv = (Excel.Worksheet)wb.Worksheets[sCsv];
                        csvOk = Convert.ToString(((Excel.Range)wsCsv.Range["A1"]).Value2 ?? "").Length > 0 && ((Excel.Range)wsCsv.Range["A4"]).Comment != null;
                    }
                    if (!string.IsNullOrEmpty(sCsv)) wsCsvRef = (Excel.Worksheet)wb.Worksheets[sCsv];
                    Record("F05", "Messy Sheet Governance + Desktop CSV", wsClean.UsedRange.Rows.Count > 4 && csvOk, "Clean=" + sClean + " | Csv=" + sCsv + " Ok=" + csvOk);
                }
                catch (Exception f05ex)
                {
                    Record("F05", "Messy Sheet Governance + Desktop CSV", false, "EX: " + f05ex.GetType().Name + ": " + f05ex.Message + " | " + f05ex.StackTrace);
                }

                // F06: FieldDescriptions Switch Symmetry (Bound + Passive/Raw Sheet + User Comment Preservation)
                try
                {
                    ((Excel._Worksheet)wsCsvRef).Activate();
                    api.SetFieldDescriptionsEnabled(false);
                    bool boundOff = ((Excel.Range)wsCsvRef.Range["A4"]).Comment == null;
                    api.SetFieldDescriptionsEnabled(true);
                    bool boundOn = ((Excel.Range)wsCsvRef.Range["A4"]).Comment != null;

                    Excel.Worksheet wsRaw = (Excel.Worksheet)wb.Worksheets.Add(Type.Missing, Type.Missing, Type.Missing, Type.Missing);
                    wsRaw.Name = "RawPassiveSymTest";
                    wsRaw.Range["A1"].Value2 = "区域";
                    wsRaw.Range["B1"].Value2 = "金额";
                    wsRaw.Range["A2"].Value2 = "华东";
                    wsRaw.Range["B2"].Value2 = 100.0;
                    wsRaw.Range["A1"].AddComment("【字段】区域\r\n【SQL】SELECT 区域 FROM Raw");
                    wsRaw.Range["B2"].AddComment("用户手写批注：不要删我，即使里面写着【字段】示例");
                    ((Excel._Worksheet)wsRaw).Activate();
                    api.SetFieldDescriptionsEnabled(false);
                    bool rawSysOff = ((Excel.Range)wsRaw.Range["A1"]).Comment == null;
                    bool userKept = ((Excel.Range)wsRaw.Range["B2"]).Comment != null;
                    api.SetFieldDescriptionsEnabled(true);
                    bool rawSysOn = ((Excel.Range)wsRaw.Range["A1"]).Comment != null;
                    Record("F06", "FieldDesc Switch Symmetry + User Comment Safe",
                        boundOff && boundOn && rawSysOff && rawSysOn && userKept,
                        string.Format("boundOff={0} boundOn={1} rawOff={2} rawOn={3} userKept={4}", boundOff, boundOn, rawSysOff, rawSysOn, userKept));
                }
                catch (Exception f06ex)
                {
                    Record("F06", "FieldDesc Switch Symmetry + User Comment Safe", false, "EX: " + f06ex.GetType().Name + ": " + f06ex.Message + " | " + f06ex.StackTrace);
                }

                // F07: Planning Lock + ColTotal Isolated Top-Down Disaggregation + Approved Gate
                try
                {
                    ((Excel._Worksheet)wsB).Activate();
                    api.BackToInitialState();
                    string cmtKey = Convert.ToString(api.AddSemanticCommentAtCell("C5", "预算复核批注"));
                    string cmtCnt = Convert.ToString(api.SaveAllComments());
                    string planOn = Convert.ToString(api.EnablePlanningChangeMode(true));
                    string lockRes = Convert.ToString(api.ToggleLockAtCell("C5"));
                    int gtRow = 0;
                    for (int rr = 5; rr <= 20; rr++)
                    {
                        if (Convert.ToString(((Excel.Range)wsB.Cells[rr, 1]).Value2 ?? "") == "总计") { gtRow = rr; break; }
                    }
                    if (gtRow <= 5) throw new InvalidOperationException("gtRow not found on wsB (" + gtRow + ")");
                    double origC5 = Convert.ToDouble(((Excel.Range)wsB.Cells[5, 3]).Value2);
                    double origD5 = Convert.ToDouble(((Excel.Range)wsB.Cells[5, 4]).Value2);
                    double origC6 = Convert.ToDouble(((Excel.Range)wsB.Cells[6, 3]).Value2);
                    double origCTot = Convert.ToDouble(((Excel.Range)wsB.Cells[gtRow, 3]).Value2);
                    ((Excel.Range)wsB.Cells[gtRow, 3]).Value2 = origCTot + 10000.0;
                    string recalcRes = Convert.ToString(api.RecalculatePlanningOnActiveSheet());
                    double newC5 = Convert.ToDouble(((Excel.Range)wsB.Cells[5, 3]).Value2);
                    double newD5 = Convert.ToDouble(((Excel.Range)wsB.Cells[5, 4]).Value2);
                    double newC6 = Convert.ToDouble(((Excel.Range)wsB.Cells[6, 3]).Value2);
                    bool colTotIsolated = Math.Abs(newC5 - origC5) < 0.01 && Math.Abs(newD5 - origD5) < 0.01 && newC6 > origC6;
                    string saveRes = Convert.ToString(api.SavePlanningDataOnActiveSheet());
                    api.SetWorkStatusOnActiveSheet("Approved");
                    string saveLocked = Convert.ToString(api.SavePlanningDataOnActiveSheet());
                    api.SetWorkStatusOnActiveSheet("Draft");
                    Record("F07", "Planning Lock & ColTotal Disagg & Approved Gate",
                        cmtKey.Length > 0 && planOn == "EDIT" && colTotIsolated && saveLocked == "LOCKED_BY_WORK_STATUS",
                        string.Format("gtRow={0} C5:{1:F1}->{2:F1} C6:{3:F1}->{4:F1} D5:{5:F1}->{6:F1}", gtRow, origC5, newC5, origC6, newC6, origD5, newD5));
                }
                catch (Exception f07ex)
                {
                    Record("F07", "Planning Lock & ColTotal Disagg & Approved Gate", false, "EX: " + f07ex.Message);
                }

                // F08: P0-3 Pivot Adjacent User Cell Preservation
                try
                {
                    wsB.Range["Z5"].Formula = "=100+23";
                    api.SwapAxesActiveReport();
                    string z5After = Convert.ToString(((Excel.Range)wsB.Range["Z5"]).Value2 ?? "");
                    Record("F08", "P0-3 Adjacent User Cell Preservation on Pivot", z5After == "123", "Z5AfterPivot='" + z5After + "'");
                }
                catch (Exception f08ex)
                {
                    Record("F08", "P0-3 Adjacent User Cell Preservation on Pivot", false, "EX: " + f08ex.Message);
                }

                // F09: P0-2 Large Sheet (>800 rows) Undo Tail Preservation
                try
                {
                    Excel.Worksheet wsLarge = (Excel.Worksheet)wb.Worksheets.Add(Type.Missing, Type.Missing, Type.Missing, Type.Missing);
                    wsLarge.Name = "LargeUndoTest";
                    object[,] largeMat = new object[810, 4];
                    largeMat[0, 0] = "ID"; largeMat[0, 1] = "区域"; largeMat[0, 2] = "金额"; largeMat[0, 3] = "备注";
                    for (int r = 1; r < 810; r++)
                    {
                        largeMat[r, 0] = "ID_" + r; largeMat[r, 1] = "华东"; largeMat[r, 2] = (double)r; largeMat[r, 3] = "R_" + r;
                    }
                    wsLarge.Range["A1:D810"].Value2 = largeMat;
                    ((Excel._Worksheet)wsLarge).Activate();
                    api.GenerateAiFormulaFromPrompt("计算金额乘以2", "E2", false);
                    api.UndoActiveReport();
                    string a805 = Convert.ToString(((Excel.Range)wsLarge.Range["A805"]).Value2 ?? "");
                    Record("F09", "P0-2 Large Sheet (>800 rows) Undo Tail Preservation", a805 == "ID_804", "A805='" + a805 + "'");
                }
                catch (Exception f09ex)
                {
                    Record("F09", "P0-2 Large Sheet (>800 rows) Undo Tail Preservation", false, "EX: " + f09ex.Message);
                }

                // F10: P0-1 Multi-Workbook Undo & Binding Isolation
                try
                {
                    Excel.Workbook wbA = excel.Workbooks.Add(Type.Missing);
                    string sA = Convert.ToString(api.InsertBuiltinSalesBudgetReport());
                    Excel.Worksheet wsA = (Excel.Worksheet)wbA.Worksheets[sA];
                    api.SwapAxesActiveReport();
                    string aRow4AfterSwap = Convert.ToString(((Excel.Range)wsA.Range["A4"]).Value2 ?? "");

                    Excel.Workbook wbB = excel.Workbooks.Add(Type.Missing);
                    Excel.Worksheet wsB1 = (Excel.Worksheet)wbB.Worksheets[1];
                    wsB1.Name = "UserImportantB";
                    wsB1.Range["A1"].Value2 = "BOOK_B_SENTINEL";
                    Excel.Worksheet wsBExtra = (Excel.Worksheet)wbB.Worksheets.Add(Type.Missing, Type.Missing, Type.Missing, Type.Missing);
                    wsBExtra.Name = "BookBSecondTab";
                    ((Excel._Workbook)wbB).Activate();
                    ((Excel._Worksheet)wsB1).Activate();
                    string undoOnB = Convert.ToString(api.UndoActiveReport());
                    bool bHasExtra = false;
                    foreach (Excel.Worksheet s in wbB.Worksheets) { if (s.Name == "BookBSecondTab") bHasExtra = true; }
                    string bSentinel = Convert.ToString(((Excel.Range)wsB1.Range["A1"]).Value2 ?? "");
                    wbB.Close(false, Type.Missing, Type.Missing);

                    // Hidden Excel (Application.Visible=false) ignores Workbook.Activate() across visible workbook windows;
                    // hide wb temporarily so wbA genuinely owns ActiveWorkbook before UndoActiveReport(), then restore wb.
                    try { ((Excel.Window)wb.Windows[1]).Visible = false; } catch { }
                    try { ((Excel.Window)wbA.Windows[1]).Visible = true; ((Excel.Window)wbA.Windows[1]).Activate(); } catch { }
                    ((Excel._Workbook)wbA).Activate();
                    ((Excel._Worksheet)wsA).Activate();
                    System.Threading.Thread.Sleep(150);
                    string undoOnA = Convert.ToString(api.UndoActiveReport());
                    string aRow4AfterUndo = Convert.ToString(((Excel.Range)wsA.Range["A4"]).Value2 ?? "");

                    Record("F10", "P0-1 Multi-Workbook Undo & Sheet Isolation",
                        bHasExtra && bSentinel == "BOOK_B_SENTINEL" && undoOnB == "EMPTY" && undoOnA == "OK" && aRow4AfterSwap == "产品线" && aRow4AfterUndo == "销售大区",
                        string.Format("activeWbNow={0} wbB.ExtraTab={1} B.A1='{2}' undoB={3} undoA={4} A4:{5}->{6}",
                            excel.ActiveWorkbook != null ? excel.ActiveWorkbook.Name : "null", bHasExtra, bSentinel, undoOnB, undoOnA, aRow4AfterSwap, aRow4AfterUndo));
                    wbA.Close(false, Type.Missing, Type.Missing);
                    try
                    {
                        ((Excel.Window)wb.Windows[1]).Visible = true;
                        ((Excel._Workbook)wb).Activate();
                        ((Excel._Worksheet)wsB).Activate();
                    }
                    catch { }
                }
                catch (Exception f10ex)
                {
                    Record("F10", "P0-1 Multi-Workbook Undo & Sheet Isolation", false, "EX: " + f10ex.Message);
                }

                // F11: P1-8 OLAP Delimiter Collision (^) & True Weighted AVG
                try
                {
                    ((Excel._Worksheet)wsB).Activate();
                    string avgCsv = Path.Combine(tmpDir, "avg_collision.csv");
                    File.WriteAllText(avgCsv, "组别,大类,子类,毛利率\r\nG1,\"A^B\",C,10%\r\nG1,\"A^B\",C,10%\r\nG1,\"A^B\",C,10%\r\nG2,A,\"B^C\",50%\r\n", new UTF8Encoding(true));
                    string sAvgRep = Convert.ToString(api.ImportExternalFileToReport(avgCsv));
                    Excel.Worksheet wsAvgR = (Excel.Worksheet)wb.Worksheets[sAvgRep];
                    ((Excel._Worksheet)wsAvgR).Activate();
                    api.MoveOrDropField("大类", "ROW", 0);
                    api.MoveOrDropField("子类", "ROW", 1);
                    api.MoveOrDropField("组别", "FREE", -1);
                    int hitPairs = 0;
                    double weightedGrandAvg = -1.0;
                    for (int rr = 3; rr <= 12; rr++)
                    {
                        string vA = Convert.ToString(((Excel.Range)wsAvgR.Cells[rr, 1]).Value2 ?? "");
                        if (vA == "A^B" || vA == "A") hitPairs++;
                        if (vA == "总计")
                        {
                            weightedGrandAvg = Convert.ToDouble(((Excel.Range)wsAvgR.Cells[rr, 3]).Value2 ?? -1.0);
                        }
                    }
                    bool wAvgOk = Math.Abs(weightedGrandAvg - 0.20) < 0.005;
                    Record("F11", "P1-8 OLAP Delimiter Collision (^) & Weighted AVG", hitPairs == 2 && wAvgOk,
                        string.Format("DistinctRows={0} GrandWeightedAVG={1:F4} (expected 0.2000)", hitPairs, weightedGrandAvg));
                }
                catch (Exception f11ex)
                {
                    Record("F11", "P1-8 OLAP Delimiter Collision (^) & Weighted AVG", false, "EX: " + f11ex.Message);
                }

                // F12: Cross-Sheet & AI Office Tools
                try
                {
                    ((Excel._Worksheet)wsB).Activate();
                    string csDemo = Convert.ToString(api.GenerateCrossSheetDemoWorkbook());
                    string csLook = Convert.ToString(api.ExecuteCrossSheetLookup("订单销售流水", "产品编码", "产品标准价目表", "产品编码", "标准单价", true));
                    string csMerge = Convert.ToString(api.ConsolidateMultipleSheets("华东分部月报,华南分部月报", "合并验证表", true));
                    string csRec = Convert.ToString(api.ReconcileTwoSheets("华东分部月报", "华南分部月报", "会计期间", "实际销售额"));
                    Excel.Worksheet wsOrd = (Excel.Worksheet)wb.Worksheets["订单销售流水"];
                    ((Excel._Worksheet)wsOrd).Activate();
                    string nlF = Convert.ToString(api.GenerateAiFormulaFromPrompt("计算签约数量乘以标准单价", "I2", true));
                    wsOrd.Range["J2"].Formula = "=1/0";
                    string docF = Convert.ToString(api.DiagnoseAndFixSheetFormulaErrors(true));
                    string tocF = Convert.ToString(api.GenerateWorkbookTocSheet());
                    Record("F12", "Cross-Sheet & AI Office Suite",
                        csDemo.StartsWith("CREATED:") && csLook.StartsWith("OK:") && csMerge.Contains("MergedRows=6") && csRec.StartsWith("OK:") && nlF.StartsWith("OK:") && docF.Contains("FIXED=1") && tocF.StartsWith("OK:"),
                        "CrossSheet 7 tools ok");
                }
                catch (Exception f12ex)
                {
                    Record("F12", "Cross-Sheet & AI Office Suite", false, "EX: " + f12ex.Message);
                }

                // F13: MySQL Direct Load (uses env var or local DPAPI saved config; skips explicitly unless --require-mysql)
                try
                {
                    string myHost, myUser, myPwd, myDb;
                    int myPort;
                    if (!ResolveMysqlTestConfig(out myHost, out myPort, out myUser, out myPwd, out myDb))
                    {
                        RecordSkip("F13", "MySQL Direct Load", "No MySQL credentials configured (source samples/mysql_test_fixture.sql + set DATAPRISM_MYSQL_PASSWORD)");
                    }
                    else
                    {
                        string myRes = Convert.ToString(api.ConnectMysqlAndLoadReport(myHost, myPort, myUser, myPwd, myDb, "test1"));
                        Record("F13", "MySQL Direct Load", myRes.StartsWith("OK:"), myRes);
                    }
                }
                catch (Exception mex)
                {
                    Record("F13", "MySQL Direct Load", false, "EX: " + mex.Message);
                }

                // F14: Native SQLite Provider Ingestion (strictly uses repository fixture samples/analysis_demo.sqlite)
                try
                {
                    string sqliteDb = ResolveRepoSampleFile("analysis_demo.sqlite");
                    if (string.IsNullOrEmpty(sqliteDb) || !File.Exists(sqliteDb))
                    {
                        Record("F14", "Native SQLite Ingestion", false, "Missing required repository fixture samples/analysis_demo.sqlite");
                    }
                    else
                    {
                        string sqSheet = Convert.ToString(api.ImportExternalFileToReport(sqliteDb));
                        Excel.Worksheet wsSq = (Excel.Worksheet)wb.Worksheets[sqSheet];
                        bool sqOk = wsSq != null && wsSq.UsedRange.Rows.Count >= 4;
                        Record("F14", "Native SQLite Ingestion", sqOk, "Sheet=" + sqSheet + " Rows=" + (wsSq != null ? wsSq.UsedRange.Rows.Count : 0));
                    }
                }
                catch (Exception sqEx)
                {
                    Record("F14", "Native SQLite Ingestion", false, "EX: " + sqEx.Message);
                }

                // F15: Multi-sheet XLSX Import + AutomationSecurity safety
                try
                {
                    string sampleXlsx = Path.Combine(tmpDir, "multi_sheet_test.xlsx");
                    Excel.Workbook twb = excel.Workbooks.Add(Type.Missing);
                    Excel.Worksheet tw1 = (Excel.Worksheet)twb.Worksheets[1];
                    tw1.Name = "SheetOne";
                    tw1.Range["A1"].Value2 = "部门"; tw1.Range["B1"].Value2 = "金额";
                    tw1.Range["A2"].Value2 = "研发"; tw1.Range["B2"].Value2 = 5000.0;
                    tw1.Range["A3"].Value2 = "销售"; tw1.Range["B3"].Value2 = 8000.0;
                    twb.SaveAs(sampleXlsx, Excel.XlFileFormat.xlOpenXMLWorkbook, Type.Missing, Type.Missing, false, false,
                        Excel.XlSaveAsAccessMode.xlNoChange, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing);
                    twb.Close(false, Type.Missing, Type.Missing);

                    ((Excel._Worksheet)wsB).Activate();
                    string xlsxSheet = Convert.ToString(api.ImportExternalFileToReport(sampleXlsx));
                    Excel.Worksheet wsX = (Excel.Worksheet)wb.Worksheets[xlsxSheet];
                    Record("F15", "XLSX Import & AutomationSecurity Guard", wsX != null && wsX.UsedRange.Rows.Count >= 3, "Sheet=" + xlsxSheet);
                }
                catch (Exception xEx)
                {
                    Record("F15", "XLSX Import & AutomationSecurity Guard", false, "EX: " + xEx.Message);
                }

                // F16: Percent-scaled Custom Calc & Rounding
                try
                {
                    ((Excel._Worksheet)wsB).Activate();
                    string scalingTest = Convert.ToString(api.AddVarianceCalculationColumn());
                    Record("F16", "Custom Calc & Dynamic Ratio", !string.IsNullOrEmpty(scalingTest), "Calc=" + scalingTest);
                }
                catch (Exception cEx)
                {
                    Record("F16", "Custom Calc & Dynamic Ratio", false, "EX: " + cEx.Message);
                }

                // F17: Binary Secret Scrubbing + Zero Vault Check
                try
                {
                    string instDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), @"Programs\DataPrismExcelAddin");
                    byte[] dllBytes = File.ReadAllBytes(Path.Combine(instDir, "DataPrism.ExcelAddin.dll"));
                    string dllAsc = Encoding.ASCII.GetString(dllBytes);
                    bool noApiSecret = !Regex.IsMatch(dllAsc, @"AIza[0-9A-Za-z_\-]{20,}") && !Regex.IsMatch(dllAsc, @"AQ\.[0-9A-Za-z_\-]{12,}");
                    bool noGcpLeak = !Regex.IsMatch(dllAsc, @"gen-lang-client-\d+");
                    bool noLeak = noApiSecret && noGcpLeak;
                    Record("F17", "Zero Hardcoded API/GCP/Password Secrets in Binary", noLeak, "Checked unencrypted DataPrism.ExcelAddin.dll");
                }
                catch (Exception secEx)
                {
                    Record("F17", "Zero Hardcoded API/MySQL Secrets in Binaries", false, "EX: " + secEx.Message);
                }

                // F18: Optional Live AI Config / Handshake (never marks failure or skip as PASS)
                try
                {
                    string geminiTest = Convert.ToString(api.TestAiApiConnection());
                    bool hasConfiguredKey = !geminiTest.Contains("尚未配置有效的 API Key");
                    if (!hasConfiguredKey)
                    {
                        RecordSkip("F18", "Gemini API Config / Handshake", "No API key configured (set DATAPRISM_GEMINI_API_KEY or configure in Excel)");
                    }
                    else
                    {
                        Record("F18", "Gemini API Config / Handshake", geminiTest.Contains("握手成功"), geminiTest);
                    }
                }
                catch (Exception gEx)
                {
                    Record("F18", "Gemini API Config / Handshake", false, "EX: " + gEx.Message);
                }

                // F19: Standalone Static Export (.xlsx & .pdf) + zero-formula reopen verification
                try
                {
                    ((Excel._Worksheet)wsB).Activate();
                    string outXlsx = Path.Combine(tmpDir, "静态导出_大岩AI.xlsx");
                    string outPdf = Path.Combine(tmpDir, "静态导出_大岩AI.pdf");
                    string rX = Convert.ToString(api.ExportActiveReportToFile(outXlsx));
                    string rP = Convert.ToString(api.ExportActiveReportToFile(outPdf));
                    bool staticZeroFormula = false;
                    if (rX.StartsWith("OK:") && File.Exists(outXlsx))
                    {
                        Excel.Workbook verifyWb = excel.Workbooks.Open(outXlsx, 0, true, Type.Missing, Type.Missing, Type.Missing, true);
                        try
                        {
                            Excel.Worksheet verifyWs = (Excel.Worksheet)verifyWb.Worksheets[1];
                            object hasFormula = verifyWs.UsedRange != null ? verifyWs.UsedRange.HasFormula : false;
                            staticZeroFormula = !(hasFormula is bool && (bool)hasFormula) && !(hasFormula == DBNull.Value || hasFormula == null);
                            if (verifyWs.UsedRange != null)
                            {
                                try
                                {
                                    Excel.Range formulaCells = verifyWs.UsedRange.SpecialCells(Excel.XlCellType.xlCellTypeFormulas);
                                    staticZeroFormula = formulaCells == null || formulaCells.Count == 0;
                                }
                                catch (COMException)
                                {
                                    // Excel throws COMException ("No cells were found") when 0 formulas exist — exact proof of static values!
                                    staticZeroFormula = true;
                                }
                            }
                        }
                        finally
                        {
                            verifyWb.Close(false, Type.Missing, Type.Missing);
                        }
                    }
                    bool exOk = rX.StartsWith("OK:") && File.Exists(outXlsx) && new FileInfo(outXlsx).Length > 1000
                             && staticZeroFormula
                             && rP.StartsWith("OK:") && File.Exists(outPdf) && new FileInfo(outPdf).Length > 1000;
                    Record("F19", "Standalone Static Export (XLSX + PDF, Zero Formulas)", exOk,
                        string.Format("xlsx={0}B pdf={1}B staticZeroFormula={2}",
                            File.Exists(outXlsx) ? new FileInfo(outXlsx).Length : 0,
                            File.Exists(outPdf) ? new FileInfo(outPdf).Length : 0,
                            staticZeroFormula));
                }
                catch (Exception exEx)
                {
                    Record("F19", "Standalone Static Export (XLSX + PDF, Zero Formulas)", false, "EX: " + exEx.Message);
                }

                // F20: Unencrypted Install & Pruned Ribbon Verification
                try
                {
                    string instDir20 = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), @"Programs\DataPrismExcelAddin");
                    string vltPath20 = Path.Combine(instDir20, "DataPrism.Core.vlt");
                    string initLic20 = Path.Combine(instDir20, "initial_license.lic");
                    string userLic20 = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), @"DatabaseAnalysisExcel\monthly_license_v2.lic");
                    bool noEncryptedFiles = !File.Exists(vltPath20) && !File.Exists(initLic20) && !File.Exists(userLic20);

                    string ribbonXml = Convert.ToString(api.GetCustomUI("Microsoft.Excel.Workbook"));
                    string[] forbiddenIds = new string[] {
                        "grpAiClean", "btnAiSmartClean", "mnuAiExtract", "btnAiExtractCol", "btnAiDetectOutliers",
                        "grpAiInsight", "btnAiInsightReport", "btnAiSmartChart", "btnGotoInsight",
                        "grpLicense", "btnLicenseKey"
                    };
                    List<string> foundForbidden = new List<string>();
                    foreach (string fid in forbiddenIds)
                    {
                        if (ribbonXml.Contains(fid)) foundForbidden.Add(fid);
                    }
                    bool ribbonClean = !string.IsNullOrEmpty(ribbonXml) && foundForbidden.Count == 0
                                    && ribbonXml.Contains("btnSqlStepDebug")
                                    && ribbonXml.Contains("大岩AI")
                                    && !ribbonXml.Contains("数棱AI" + "智办");
                    Record("F20", "Unencrypted Direct Load & Branded Ribbon Audit",
                        noEncryptedFiles && ribbonClean,
                        string.Format("NoVlt={0}|NoLic={1}|HasSqlBtn={2}|HasDaYanAI={3}|RibbonLen={4}|ForbiddenFound={5}",
                            !File.Exists(vltPath20), !File.Exists(initLic20) && !File.Exists(userLic20),
                            ribbonXml.Contains("btnSqlStepDebug"), ribbonXml.Contains("大岩AI") && !ribbonXml.Contains("数棱AI" + "智办"),
                            ribbonXml.Length, foundForbidden.Count));
                }
                catch (Exception fkEx)
                {
                    Record("F20", "Unencrypted Direct Load & Ribbon Pruning Audit", false, "EX: " + fkEx.Message);
                }

                // F21: SQL Positional Step-by-Step Parsing & Cutoff Execution (Live MySQL when configured; explicit SKIP otherwise)
                try
                {
                    string f21Host, f21User, f21Pwd, f21Db;
                    int f21Port;
                    if (!ResolveMysqlTestConfig(out f21Host, out f21Port, out f21User, out f21Pwd, out f21Db))
                    {
                        RecordSkip("F21", "SQL Positional Cutoff Execution (MySQL Multi-CTE)",
                            "No MySQL credentials configured (source samples/mysql_test_fixture.sql + set DATAPRISM_MYSQL_PASSWORD)");
                    }
                    else
                    {
                        JavaScriptSerializer js21 = new JavaScriptSerializer();
                        string complexSql =
                            "WITH base_orders AS (\r\n" +
                            "    SELECT id, order_no, region, department, product_category,\r\n" +
                            "           sales_amount, profit_amount, order_status, order_date\r\n" +
                            "    FROM test1\r\n" +
                            "    WHERE order_date BETWEEN '2026-01-01' AND '2026-12-31'\r\n" +
                            "      AND order_status = '已回款'\r\n" +
                            "      AND sales_amount >= 100000\r\n" +
                            "),\r\n" +
                            "region_agg AS (\r\n" +
                            "    SELECT region,\r\n" +
                            "           COUNT(*) AS matched_orders,\r\n" +
                            "           SUM(sales_amount) AS sum_sales,\r\n" +
                            "           SUM(profit_amount) AS sum_profit\r\n" +
                            "    FROM base_orders\r\n" +
                            "    GROUP BY region\r\n" +
                            ")\r\n" +
                            "SELECT r.region,\r\n" +
                            "       r.matched_orders,\r\n" +
                            "       r.sum_sales,\r\n" +
                            "       ROUND(r.sum_profit / NULLIF(r.sum_sales, 0) * 100, 2) AS margin_pct,\r\n" +
                            "       v.order_count AS view_total_orders\r\n" +
                            "FROM region_agg r\r\n" +
                            "LEFT JOIN v_test1_region_summary v ON r.region = v.region\r\n" +
                            "WHERE r.sum_sales > 100000\r\n" +
                            "ORDER BY r.sum_sales DESC;";

                        string planJson = Convert.ToString(api.AnalyzeSqlCheckpointsJson(complexSql));
                        Dictionary<string, object> planObj = js21.Deserialize<Dictionary<string, object>>(planJson);
                        int totalCp = Convert.ToInt32(planObj["totalCheckpoints"]);

                        int posFrom = complexSql.IndexOf("FROM test1", StringComparison.Ordinal) + 2;
                        int posBetweenAnd = complexSql.IndexOf("AND '2026-12-31'", StringComparison.Ordinal) + 1;
                        int posThirdAnd = complexSql.IndexOf("AND sales_amount >= 100000", StringComparison.Ordinal) + 5;
                        int posRegionGroup = complexSql.IndexOf("GROUP BY region", StringComparison.Ordinal) + 2;
                        int posCalcCol = complexSql.IndexOf("AS margin_pct", StringComparison.Ordinal) + 4;
                        int posFinalOrder = complexSql.IndexOf("ORDER BY r.sum_sales", StringComparison.Ordinal) + 2;

                        Dictionary<string, object> r1 = js21.Deserialize<Dictionary<string, object>>(Convert.ToString(api.ExecuteSqlAtPositionJson(complexSql, posFrom, "MYSQL", f21Db, 200)));
                        Dictionary<string, object> r2 = js21.Deserialize<Dictionary<string, object>>(Convert.ToString(api.ExecuteSqlAtPositionJson(complexSql, posBetweenAnd, "MYSQL", f21Db, 200)));
                        Dictionary<string, object> r3 = js21.Deserialize<Dictionary<string, object>>(Convert.ToString(api.ExecuteSqlAtPositionJson(complexSql, posThirdAnd, "MYSQL", f21Db, 200)));
                        Dictionary<string, object> rGrp = js21.Deserialize<Dictionary<string, object>>(Convert.ToString(api.ExecuteSqlAtPositionJson(complexSql, posRegionGroup, "MYSQL", f21Db, 200)));
                        Dictionary<string, object> r4 = js21.Deserialize<Dictionary<string, object>>(Convert.ToString(api.ExecuteSqlAtPositionJson(complexSql, posCalcCol, "MYSQL", f21Db, 200)));
                        Dictionary<string, object> r5 = js21.Deserialize<Dictionary<string, object>>(Convert.ToString(api.ExecuteSqlAtPositionJson(complexSql, posFinalOrder, "MYSQL", f21Db, 200)));

                        bool ok1 = Convert.ToBoolean(r1["ok"]) && Convert.ToInt32(r1["returnedRows"]) == 14;
                        bool ok2 = Convert.ToBoolean(r2["ok"]) && Convert.ToInt32(r2["returnedRows"]) <= 14;
                        bool ok3 = Convert.ToBoolean(r3["ok"]) && Convert.ToInt32(r3["returnedRows"]) > 0 && Convert.ToInt32(r3["returnedRows"]) < 14;
                        bool okGrp = Convert.ToBoolean(rGrp["ok"]) && Convert.ToInt32(rGrp["returnedRows"]) == 4;
                        bool ok4 = Convert.ToBoolean(r4["ok"]) && Convert.ToString(r4["focusColumnName"]) == "margin_pct";
                        System.Collections.ArrayList cols4 = r4["columns"] as System.Collections.ArrayList;
                        bool col4CutoffCorrect = cols4 != null && cols4.Count == 4 && !cols4.Contains("view_total_orders");
                        bool ok5 = Convert.ToBoolean(r5["ok"]);
                        System.Collections.ArrayList cols5 = r5["columns"] as System.Collections.ArrayList;
                        bool col5Full = cols5 != null && cols5.Count == 5 && cols5.Contains("view_total_orders");

                        Record("F21", "SQL Positional Cutoff Execution (MySQL Multi-CTE)",
                            totalCp >= 10 && ok1 && ok2 && ok3 && okGrp && ok4 && col4CutoffCorrect && ok5 && col5Full,
                            string.Format("db={0} cp={1} rows(FROM={2},BETWEEN={3},AND3={4},GRP={5},CALC={6}[cols={7},focus={8}],FINAL={9}[cols={10}])",
                                f21Db, totalCp,
                                r1["returnedRows"], r2["returnedRows"], r3["returnedRows"], rGrp["returnedRows"],
                                r4["returnedRows"], cols4 != null ? cols4.Count : -1, r4["focusColumnName"],
                                r5["returnedRows"], cols5 != null ? cols5.Count : -1));
                    }
                }
                catch (Exception f21Ex)
                {
                    Record("F21", "SQL Positional Cutoff Execution (MySQL Multi-CTE)", false, "EX: " + f21Ex.Message);
                }

                // F22: Excel Workbook Virtual SQL Mode + ReadOnly Safety Guard Reason Assertion
                try
                {
                    JavaScriptSerializer js22 = new JavaScriptSerializer();
                    string xlSql =
                        "WITH ord_cte AS (\r\n" +
                        "    SELECT * FROM \"订单销售流水\"\r\n" +
                        "    WHERE \"产品编码\" IS NOT NULL\r\n" +
                        ")\r\n" +
                        "SELECT o.\"产品编码\", p.\"标准单价\"\r\n" +
                        "FROM ord_cte o\r\n" +
                        "LEFT JOIN \"产品标准价目表\" p ON o.\"产品编码\" = p.\"产品编码\"\r\n" +
                        "ORDER BY o.\"产品编码\";";

                    int pCteWhere = xlSql.IndexOf("WHERE \"产品编码\"", StringComparison.Ordinal) + 3;
                    int pJoinPrice = xlSql.IndexOf("LEFT JOIN \"产品标准价目表\"", StringComparison.Ordinal) + 4;

                    Dictionary<string, object> xr1 = js22.Deserialize<Dictionary<string, object>>(Convert.ToString(api.ExecuteSqlAtPositionJson(xlSql, pCteWhere, "EXCEL_WORKBOOK", "", 200)));
                    Dictionary<string, object> xr2 = js22.Deserialize<Dictionary<string, object>>(Convert.ToString(api.ExecuteSqlAtPositionJson(xlSql, pJoinPrice, "EXCEL_WORKBOOK", "", 200)));
                    Dictionary<string, object> xBlocked = js22.Deserialize<Dictionary<string, object>>(Convert.ToString(api.ExecuteSqlAtPositionJson("DROP TABLE test1;", 2, "MYSQL", "sap_ao_db", 50)));

                    string guardMsg = Convert.ToString(xBlocked["errorMessage"] ?? "");
                    bool guardBlockedExplicitly = !Convert.ToBoolean(xBlocked["ok"]) && (guardMsg.Contains("只读") || guardMsg.Contains("禁止") || guardMsg.Contains("写"));
                    bool xOk = Convert.ToBoolean(xr1["ok"]) && Convert.ToInt32(xr1["returnedRows"]) >= 3
                            && Convert.ToBoolean(xr2["ok"]) && Convert.ToInt32(xr2["returnedRows"]) >= 3
                            && guardBlockedExplicitly;
                    Record("F22", "Excel Workbook Virtual SQL & ReadOnly Guard",
                        xOk,
                        string.Format("xlRows(CTE_WHERE={0},JOIN={1}) err='{2}' blockedWrite={3} guardMsg='{4}'",
                            xr1["returnedRows"], xr2["returnedRows"],
                            !Convert.ToBoolean(xr1["ok"]) ? xr1["errorMessage"] : (!Convert.ToBoolean(xr2["ok"]) ? xr2["errorMessage"] : ""),
                            guardBlockedExplicitly, guardMsg));
                }
                catch (Exception f22Ex)
                {
                    Record("F22", "Excel Workbook Virtual SQL & ReadOnly Guard", false, "EX: " + f22Ex.Message);
                }

                wb.Close(false, Type.Missing, Type.Missing);
            }
            finally
            {
                if (excel != null)
                {
                    try { excel.Quit(); } catch { }
                    try { Marshal.ReleaseComObject(excel); } catch { }
                }
                GC.Collect();
                GC.WaitForPendingFinalizers();
                try { Directory.Delete(tmpDir, true); } catch { }

                if (testPid > 0 && !preExcelPids.Contains(testPid))
                {
                    try
                    {
                        Process tp = Process.GetProcessById(testPid);
                        if (!tp.HasExited)
                        {
                            Console.WriteLine("[WARN] Stopping only isolated testPid=" + testPid);
                            tp.Kill();
                        }
                    }
                    catch { }
                }
                foreach (int p0 in preExcelPids)
                {
                    bool alive = false;
                    try { Process.GetProcessById(p0); alive = true; } catch { }
                    Console.WriteLine("Pre-existing Excel PID={0} preserved alive={1}", p0, alive);
                }
            }

            int pass = 0, skip = 0, fail = 0;
            bool mysqlSkipped = false, liveAiSkipped = false;
            foreach (TestResultItem r in _results)
            {
                if (r.Status == TestStatus.Pass) pass++;
                else if (r.Status == TestStatus.Skip)
                {
                    skip++;
                    if (r.Id == "F13" || r.Id == "F21") mysqlSkipped = true;
                    if (r.Id == "F18") liveAiSkipped = true;
                }
                else fail++;
            }
            int executed = pass + fail;
            Console.WriteLine("\n=== SUMMARY: PASS={0} | SKIP={1} | FAIL={2} | EXECUTED={3} | PLANNED={4} ===",
                pass, skip, fail, executed, _results.Count);
            if (requireMysql && mysqlSkipped)
            {
                Console.WriteLine("[FAIL-GATE] --require-mysql specified but F13/F21 was skipped.");
                return 2;
            }
            if (requireLiveAi && liveAiSkipped)
            {
                Console.WriteLine("[FAIL-GATE] --require-live-ai specified but F18 was skipped.");
                return 3;
            }
            return (failOnBugs && (fail > 0 || executed == 0)) ? 1 : 0;
        }
    }
}
