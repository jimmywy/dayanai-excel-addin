using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Web.Script.Serialization;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;

namespace DataPrism.ExcelAddin
{
    public class SqlStepExecResult
    {
        public bool Ok;
        public string ErrorMessage = "";
        public string CheckpointId = "";
        public string CheckpointLabel = "";
        public string Category = "";
        public int Line = 1;
        public string CutoffSql = "";
        public string ExecutedSql = "";
        public string FocusColumnName = "";
        public int ScopeStartOffset;
        public int ScopeEndOffset;
        public int HighlightStartOffset;
        public int HighlightEndOffset;
        public int ReturnedRows;
        public long TotalRows = -1;
        public long ElapsedMs;
        public List<string> Columns = new List<string>();
        public List<string[]> Rows = new List<string[]>();
    }

    public static class SqlStepExecutionService
    {
        /// <summary>
        /// Executes read-only SQL against a SQLite database file using sqlite3.exe (or python sqlite3 fallback).
        /// </summary>
        public static MysqlTableResult ExecuteSqliteReadOnlyQuery(string dbPath, string sql)
        {
            MysqlTableResult res = new MysqlTableResult();
            if (string.IsNullOrEmpty(dbPath) || !File.Exists(dbPath))
            {
                res.ErrorMessage = "SQLite 数据库文件不存在：" + (dbPath ?? "");
                return res;
            }
            string reason;
            if (!SqlCheckpointEngine.IsSafeReadOnlyQuery(sql, out reason))
            {
                res.ErrorMessage = "安全拦截：" + reason;
                return res;
            }

            string cleanSql = (sql ?? "").Trim();
            if (!cleanSql.EndsWith(";")) cleanSql += ";";

            try
            {
                string cli = DataProvidersAndGovernance.FindSqliteCliPath();
                if (!string.IsNullOrEmpty(cli))
                {
                    string csv = RunSqliteQueryCsvViaCli(cli, dbPath, cleanSql, true);
                    PopulateResultFromCsv(res, csv);
                    return res;
                }

                string py = DataProvidersAndGovernance.FindPythonExePath();
                if (!string.IsNullOrEmpty(py))
                {
                    string csv = RunSqliteQueryCsvViaPython(py, dbPath, cleanSql, true);
                    PopulateResultFromCsv(res, csv);
                    return res;
                }

                res.ErrorMessage = "未检测到本机 sqlite3.exe 或 Python sqlite3 运行环境。";
            }
            catch (Exception ex)
            {
                res.ErrorMessage = ex.Message;
            }
            return res;
        }

        private static void PopulateResultFromCsv(MysqlTableResult res, string csv)
        {
            string[,] grid = DataProvidersAndGovernance.ParseDelimitedTextToGrid(csv ?? "", ',');
            int rCount = grid.GetLength(0);
            int cCount = grid.GetLength(1);
            if (rCount == 0 || cCount == 0 || (rCount == 1 && string.IsNullOrEmpty(grid[0, 0]) && cCount == 1))
            {
                res.Ok = true;
                return;
            }
            for (int c = 0; c < cCount; c++)
            {
                res.Columns.Add(grid[0, c] ?? ("col_" + (c + 1)));
            }
            for (int r = 1; r < rCount; r++)
            {
                string[] row = new string[cCount];
                for (int c = 0; c < cCount; c++)
                {
                    row[c] = grid[r, c] ?? "";
                }
                res.Rows.Add(row);
            }
            res.Ok = true;
        }

        private static string RunSqliteQueryCsvViaCli(string cliPath, string dbPath, string sqlText, bool includeHeaders)
        {
            string cleanupTemp;
            string safeDbPath = DataProvidersAndGovernance.PrepareCliReadableSqlitePath(dbPath, out cleanupTemp);
            try
            {
                ProcessStartInfo psi = new ProcessStartInfo();
                psi.FileName = cliPath;
                psi.Arguments = string.Format("-csv {0} -nullvalue \"NULL\" \"{1}\"",
                    includeHeaders ? "-header" : "-noheader",
                    safeDbPath.Replace("\"", ""));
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
                    if (!ok) { try { p.Kill(); } catch { } throw new TimeoutException("SQLite 查询超时（>15 秒）。"); }
                    if (p.ExitCode != 0) throw new InvalidOperationException("SQLite 执行错误：" + errSb.ToString().Trim());
                    return stdout;
                }
            }
            finally
            {
                DataProvidersAndGovernance.CleanupTempSqlitePath(cleanupTemp);
            }
        }

        private static string RunSqliteQueryCsvViaPython(string pyPath, string dbPath, string sqlText, bool includeHeaders)
        {
            // Pass SQL cleanly via stdin to preserve newlines/quotes/Unicode
            string pyScript =
                "import sqlite3,sys,csv;" +
                "sql=sys.stdin.read();" +
                "con=sqlite3.connect('file:'+sys.argv[1]+'?mode=ro',uri=True);" +
                "cur=con.cursor();" +
                "cur.execute(sql);" +
                "w=csv.writer(sys.stdout,lineterminator='\\n');" +
                "(w.writerow([d[0] for d in cur.description]) if sys.argv[2]=='1' and cur.description else None);" +
                "[w.writerow(['NULL' if v is None else str(v) for v in r]) for r in cur.fetchall()]";

            ProcessStartInfo psi = new ProcessStartInfo();
            psi.FileName = pyPath;
            psi.Arguments = string.Format("-X utf8 -c \"{0}\" \"{1}\" {2}",
                pyScript.Replace("\"", "\\\""),
                dbPath.Replace("\"", ""),
                includeHeaders ? "1" : "0");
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
                    sw.Write(sqlText);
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
                if (!ok) { try { p.Kill(); } catch { } throw new TimeoutException("Python SQLite 查询超时。"); }
                if (p.ExitCode != 0) throw new InvalidOperationException("SQLite 错误：" + errSb.ToString().Trim());
                return stdout;
            }
        }

        private static bool ExecuteSqliteBuildScript(string dbPath, string buildSqlScript, out string errorMsg)
        {
            errorMsg = "";
            string cli = DataProvidersAndGovernance.FindSqliteCliPath();
            if (!string.IsNullOrEmpty(cli))
            {
                ProcessStartInfo psi = new ProcessStartInfo();
                psi.FileName = cli;
                psi.Arguments = string.Format("\"{0}\"", dbPath.Replace("\"", ""));
                psi.UseShellExecute = false;
                psi.CreateNoWindow = true;
                psi.RedirectStandardInput = true;
                psi.RedirectStandardOutput = true;
                psi.RedirectStandardError = true;
                psi.StandardErrorEncoding = Encoding.UTF8;
                using (Process p = Process.Start(psi))
                {
                    using (StreamWriter sw = new StreamWriter(p.StandardInput.BaseStream, new UTF8Encoding(false)))
                    {
                        sw.Write(buildSqlScript);
                    }
                    string err = p.StandardError.ReadToEnd();
                    string _ = p.StandardOutput.ReadToEnd();
                    bool ok = p.WaitForExit(20000);
                    if (!ok) { try { p.Kill(); } catch { } errorMsg = "构建工作簿虚拟 SQLite 超时。"; return false; }
                    if (p.ExitCode != 0) { errorMsg = err.Trim(); return false; }
                    return true;
                }
            }

            string py = DataProvidersAndGovernance.FindPythonExePath();
            if (!string.IsNullOrEmpty(py))
            {
                string pyScript = "import sqlite3,sys;sql=sys.stdin.read();con=sqlite3.connect(sys.argv[1]);con.executescript(sql);con.commit();con.close()";
                ProcessStartInfo psi = new ProcessStartInfo();
                psi.FileName = py;
                psi.Arguments = string.Format("-X utf8 -c \"{0}\" \"{1}\"", pyScript, dbPath.Replace("\"", ""));
                psi.UseShellExecute = false;
                psi.CreateNoWindow = true;
                psi.RedirectStandardInput = true;
                psi.RedirectStandardOutput = true;
                psi.RedirectStandardError = true;
                psi.StandardErrorEncoding = Encoding.UTF8;
                using (Process p = Process.Start(psi))
                {
                    using (StreamWriter sw = new StreamWriter(p.StandardInput.BaseStream, new UTF8Encoding(false)))
                    {
                        sw.Write(buildSqlScript);
                    }
                    string err = p.StandardError.ReadToEnd();
                    bool ok = p.WaitForExit(20000);
                    if (!ok) { try { p.Kill(); } catch { } errorMsg = "Python 构建工作簿 SQLite 超时。"; return false; }
                    if (p.ExitCode != 0) { errorMsg = err.Trim(); return false; }
                    return true;
                }
            }

            errorMsg = "未检测到本机 sqlite3.exe 或 Python，无法将当前 Excel 工作簿映射为本地 SQL 引擎。";
            return false;
        }

        /// <summary>
        /// Exports non-empty worksheets of the active workbook into a fresh temporary SQLite database
        /// so users can write and step-debug multi-table SQL directly on their Excel workbook.
        /// </summary>
        public static string SyncWorkbookToTempSqlite(
            Excel.Application app,
            string existingTempDbPath,
            out List<string> tableSummaries,
            out string schemaContextText,
            out string errorMsg)
        {
            tableSummaries = new List<string>();
            schemaContextText = "";
            errorMsg = "";
            if (app == null || app.Workbooks.Count == 0)
            {
                errorMsg = "当前无打开的 Excel 工作簿。";
                return "";
            }
            Excel.Workbook wb = app.ActiveWorkbook;
            if (wb == null)
            {
                errorMsg = "当前无活动工作簿。";
                return "";
            }

            string dbPath = string.IsNullOrEmpty(existingTempDbPath)
                ? Path.Combine(Path.GetTempPath(), "dp_xl_sql_" + Guid.NewGuid().ToString("N").Substring(0, 8) + ".sqlite")
                : existingTempDbPath;
            try { if (File.Exists(dbPath)) File.Delete(dbPath); } catch { }

            StringBuilder sqlBuild = new StringBuilder();
            StringBuilder schemaSb = new StringBuilder();
            sqlBuild.AppendLine("PRAGMA synchronous = OFF;");
            sqlBuild.AppendLine("PRAGMA journal_mode = MEMORY;");
            sqlBuild.AppendLine("BEGIN;");

            int tableCount = 0;
            foreach (Excel.Worksheet ws in wb.Worksheets)
            {
                SheetSchemaInfo sc = AiOfficeAndCrossSheetEngine.InspectSheetSchema(ws);
                if (sc == null || sc.Columns.Count == 0) continue;

                Excel.Range used = ws.UsedRange;
                if (used == null) continue;
                object rawVal = used.Value2;
                object[,] mat = rawVal as object[,];
                int baseR = used.Row;
                int baseC = used.Column;
                int rCount = used.Rows.Count;
                int cCount = used.Columns.Count;
                if (mat == null || rCount < sc.HeaderRow - baseR + 1) continue;

                string tblIdent = "\"" + ws.Name.Replace("\"", "\"\"") + "\"";
                HashSet<string> usedCols = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                List<string> colNames = new List<string>(sc.Columns.Count);
                List<string> colDefs = new List<string>(sc.Columns.Count);

                for (int c = 0; c < sc.Columns.Count; c++)
                {
                    string h = (sc.Columns[c].HeaderName ?? ("col_" + (c + 1))).Trim();
                    if (h.Length == 0) h = "col_" + (c + 1);
                    string uniq = h;
                    int suffix = 2;
                    while (usedCols.Contains(uniq)) { uniq = h + "_" + suffix; suffix++; }
                    usedCols.Add(uniq);
                    colNames.Add(uniq);
                    colDefs.Add("\"" + uniq.Replace("\"", "\"\"") + "\" " + (sc.Columns[c].IsMostlyNumeric ? "REAL" : "TEXT"));
                }

                sqlBuild.AppendFormat("DROP TABLE IF EXISTS {0};\r\n", tblIdent);
                sqlBuild.AppendFormat("CREATE TABLE {0} ({1});\r\n", tblIdent, string.Join(", ", colDefs.ToArray()));

                int maxRows = Math.Min(sc.DataEndRow, sc.DataStartRow + 19999);
                int inserted = 0;
                List<string> colQuotedList = new List<string>(colNames.Count);
                for (int c = 0; c < colNames.Count; c++) colQuotedList.Add("\"" + colNames[c].Replace("\"", "\"\"") + "\"");
                string colHeaderCsv = string.Join(", ", colQuotedList.ToArray());

                for (int r = sc.DataStartRow; r <= maxRows; r++)
                {
                    int mr = r - baseR + 1;
                    if (mr < 1 || mr > rCount) continue;

                    bool anyVal = false;
                    List<string> rowVals = new List<string>(sc.Columns.Count);
                    for (int c = 0; c < sc.Columns.Count; c++)
                    {
                        int mc = sc.Columns[c].ColIndex - baseC + 1;
                        object cellObj = (mc >= 1 && mc <= cCount) ? mat[mr, mc] : null;
                        string cellStr = cellObj != null ? Convert.ToString(cellObj).Trim() : "";
                        if (cellStr.Length > 0) anyVal = true;

                        if (cellStr.Length == 0)
                        {
                            rowVals.Add("NULL");
                        }
                        else if (sc.Columns[c].IsMostlyNumeric)
                        {
                            double numVal;
                            if (double.TryParse(cellStr.Replace(",", ""), NumberStyles.Any, CultureInfo.InvariantCulture, out numVal))
                                rowVals.Add(numVal.ToString(CultureInfo.InvariantCulture));
                            else
                                rowVals.Add("'" + cellStr.Replace("'", "''") + "'");
                        }
                        else
                        {
                            rowVals.Add("'" + cellStr.Replace("'", "''") + "'");
                        }
                    }
                    if (!anyVal) continue;
                    sqlBuild.AppendFormat("INSERT INTO {0} ({1}) VALUES ({2});\r\n", tblIdent, colHeaderCsv, string.Join(", ", rowVals.ToArray()));
                    inserted++;
                }

                tableCount++;
                tableSummaries.Add(string.Format("{0}({1}行)", ws.Name, inserted));
                schemaSb.AppendFormat("表 `{0}` ({1}行): {2}\r\n", ws.Name, inserted, string.Join(", ", colNames.ToArray()));
            }

            sqlBuild.AppendLine("COMMIT;");
            if (tableCount == 0)
            {
                errorMsg = "当前工作簿中未找到含结构化表头的工作表。";
                return "";
            }

            if (!ExecuteSqliteBuildScript(dbPath, sqlBuild.ToString(), out errorMsg))
            {
                return "";
            }
            schemaContextText = schemaSb.ToString();
            return dbPath;
        }

        /// <summary>
        /// Parses SQL, locates the calculation checkpoint at caretOffset (or uses selectedText if complete read-only SQL),
        /// executes ONLY up to that checkpoint, and returns full result rows + metadata.
        /// </summary>
        public static SqlStepExecResult ExecuteAtPosition(
            string fullSql,
            int caretOffset,
            string selectedSql,
            string engineMode,
            string targetDbOrPath,
            AiLlmConfig cfg,
            int maxRows)
        {
            SqlStepExecResult res = new SqlStepExecResult();
            Stopwatch sw = Stopwatch.StartNew();
            if (maxRows <= 0) maxRows = 200;

            string sel = (selectedSql ?? "").Trim();
            SqlCheckpoint cp = null;

            if (sel.Length >= 6)
            {
                // Allow direct execution if user deliberately selected a read-only SQL/subquery fragment
                string unwrapped = sel;
                if (unwrapped.StartsWith("(") && unwrapped.EndsWith(")"))
                {
                    unwrapped = unwrapped.Substring(1, unwrapped.Length - 2).Trim();
                }
                string reason;
                if (SqlCheckpointEngine.IsSafeReadOnlyQuery(unwrapped, out reason))
                {
                    cp = new SqlCheckpoint
                    {
                        Id = "SELECTED_SNIPPET",
                        Category = "SELECTION",
                        Label = "选中代码片段查询",
                        Line = 1,
                        CutoffSql = unwrapped,
                        CountSql = "",
                        IsExecutable = true
                    };
                }
            }

            if (cp == null)
            {
                SqlAnalysisPlan plan = SqlCheckpointEngine.Parse(fullSql ?? "");
                cp = plan.FindCheckpointAtOffset(caretOffset);
                if (cp == null)
                {
                    res.ErrorMessage = !string.IsNullOrEmpty(plan.ParseWarning) ? plan.ParseWarning : "未能从 SQL 中解析出可执行计算节点。";
                    return res;
                }
            }

            res.CheckpointId = cp.Id;
            res.CheckpointLabel = cp.Label;
            res.Category = cp.Category;
            res.Line = cp.Line;
            res.CutoffSql = cp.CutoffSql;
            res.FocusColumnName = cp.FocusColumnName ?? "";
            res.ScopeStartOffset = cp.ScopeStartOffset;
            res.ScopeEndOffset = cp.ScopeEndOffset;
            res.HighlightStartOffset = cp.StartOffset;
            res.HighlightEndOffset = cp.EndOffset;

            if (!cp.IsExecutable || string.IsNullOrEmpty(cp.CutoffSql))
            {
                res.ErrorMessage = cp.Label;
                return res;
            }

            string execReason;
            if (!SqlCheckpointEngine.IsSafeReadOnlyQuery(cp.CutoffSql, out execReason))
            {
                res.ErrorMessage = "只读安全拦截：" + execReason;
                return res;
            }

            bool truncated;
            string previewSql = SqlCheckpointEngine.ApplyPreviewLimit(cp.CutoffSql, maxRows, out truncated);
            res.ExecutedSql = previewSql;

            string mode = (engineMode ?? "MYSQL").Trim().ToUpperInvariant();
            MysqlTableResult mr;
            if (mode == "SQLITE" || mode == "EXCEL_WORKBOOK")
            {
                mr = ExecuteSqliteReadOnlyQuery(targetDbOrPath, previewSql);
            }
            else
            {
                mr = GeminiExcelMysqlAgent.ExecuteMysqlQuery(cfg ?? AiOfficeAndCrossSheetEngine.LoadLlmConfig(), targetDbOrPath, previewSql);
            }

            if (!mr.Ok)
            {
                res.ElapsedMs = sw.ElapsedMilliseconds;
                res.ErrorMessage = mr.ErrorMessage;
                return res;
            }

            res.Columns = mr.Columns;
            res.Rows = mr.Rows;
            res.ReturnedRows = mr.Rows.Count;
            res.TotalRows = mr.Rows.Count;

            // Compute exact total row count only if preview hit maxRows cap and CountSql is available
            if (truncated && mr.Rows.Count >= maxRows && !string.IsNullOrEmpty(cp.CountSql))
            {
                try
                {
                    MysqlTableResult cntRes = (mode == "SQLITE" || mode == "EXCEL_WORKBOOK")
                        ? ExecuteSqliteReadOnlyQuery(targetDbOrPath, cp.CountSql)
                        : GeminiExcelMysqlAgent.ExecuteMysqlQuery(cfg ?? AiOfficeAndCrossSheetEngine.LoadLlmConfig(), targetDbOrPath, cp.CountSql);
                    if (cntRes.Ok && cntRes.Rows.Count > 0 && cntRes.Rows[0].Length > 0)
                    {
                        long totalParsed;
                        if (long.TryParse(cntRes.Rows[0][0], out totalParsed))
                        {
                            res.TotalRows = totalParsed;
                        }
                    }
                }
                catch { }
            }

            res.Ok = true;
            res.ElapsedMs = sw.ElapsedMilliseconds;
            return res;
        }

        public static string AnalyzeSqlCheckpointsJson(string sql)
        {
            SqlAnalysisPlan plan = SqlCheckpointEngine.Parse(sql ?? "");
            List<Dictionary<string, object>> items = new List<Dictionary<string, object>>(plan.AllCheckpoints.Count);
            for (int i = 0; i < plan.AllCheckpoints.Count; i++)
            {
                SqlCheckpoint cp = plan.AllCheckpoints[i];
                Dictionary<string, object> d = new Dictionary<string, object>();
                d["id"] = cp.Id;
                d["orderIndex"] = cp.OrderIndex;
                d["indentLevel"] = cp.IndentLevel;
                d["category"] = cp.Category;
                d["label"] = cp.Label;
                d["line"] = cp.Line;
                d["startOffset"] = cp.StartOffset;
                d["endOffset"] = cp.EndOffset;
                d["cutoffSql"] = cp.CutoffSql;
                d["focusColumnName"] = cp.FocusColumnName ?? "";
                d["showInTree"] = cp.ShowInTree;
                d["isExecutable"] = cp.IsExecutable;
                items.Add(d);
            }
            Dictionary<string, object> root = new Dictionary<string, object>();
            root["warning"] = plan.ParseWarning ?? "";
            root["totalCheckpoints"] = plan.AllCheckpoints.Count;
            root["treeCheckpoints"] = plan.TreeCheckpoints.Count;
            root["checkpoints"] = items;
            JavaScriptSerializer js = new JavaScriptSerializer();
            js.MaxJsonLength = 8 * 1024 * 1024;
            return js.Serialize(root);
        }

        public static string ExecuteSqlAtPositionJson(
            Excel.Application app,
            string sql,
            int caretOffset,
            string engineMode,
            string targetDbOrPath,
            int maxRows)
        {
            string mode = (engineMode ?? "MYSQL").Trim().ToUpperInvariant();
            string tempXlDb = "";
            try
            {
                string target = targetDbOrPath ?? "";
                if (mode == "EXCEL_WORKBOOK")
                {
                    List<string> summaries;
                    string schemaCtx, syncErr;
                    tempXlDb = SyncWorkbookToTempSqlite(app, "", out summaries, out schemaCtx, out syncErr);
                    if (string.IsNullOrEmpty(tempXlDb))
                    {
                        Dictionary<string, object> errObj = new Dictionary<string, object>();
                        errObj["ok"] = false;
                        errObj["errorMessage"] = syncErr;
                        return new JavaScriptSerializer().Serialize(errObj);
                    }
                    target = tempXlDb;
                }

                AiLlmConfig cfg = AiOfficeAndCrossSheetEngine.LoadLlmConfig();
                SqlStepExecResult r = ExecuteAtPosition(sql, caretOffset, "", mode, target, cfg, maxRows);

                Dictionary<string, object> obj = new Dictionary<string, object>();
                obj["ok"] = r.Ok;
                obj["errorMessage"] = r.ErrorMessage ?? "";
                obj["checkpointId"] = r.CheckpointId ?? "";
                obj["checkpointLabel"] = r.CheckpointLabel ?? "";
                obj["category"] = r.Category ?? "";
                obj["line"] = r.Line;
                obj["cutoffSql"] = r.CutoffSql ?? "";
                obj["executedSql"] = r.ExecutedSql ?? "";
                obj["focusColumnName"] = r.FocusColumnName ?? "";
                obj["returnedRows"] = r.ReturnedRows;
                obj["totalRows"] = r.TotalRows;
                obj["elapsedMs"] = r.ElapsedMs;
                obj["columns"] = r.Columns;
                obj["rows"] = r.Rows;
                JavaScriptSerializer js = new JavaScriptSerializer();
                js.MaxJsonLength = 16 * 1024 * 1024;
                return js.Serialize(obj);
            }
            finally
            {
                if (!string.IsNullOrEmpty(tempXlDb))
                {
                    try { if (File.Exists(tempXlDb)) File.Delete(tempXlDb); } catch { }
                }
            }
        }
    }

    public class SqlStepDebuggerControl : UserControl
    {
        private const int WM_SETREDRAW = 0x000B;
        private const int EM_GETSCROLLPOS = 0x04DD;
        private const int EM_SETSCROLLPOS = 0x04DE;

        [StructLayout(LayoutKind.Sequential)]
        private struct POINT { public int X; public int Y; }

        [DllImport("user32.dll")]
        private static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, IntPtr lParam);

        [DllImport("user32.dll")]
        private static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, ref POINT lParam);

        private readonly CoreEngineController _controller;
        private readonly Excel.Application _excelApp;
        private readonly Action<string> _statusCallback;

        private ComboBox _cboSource;
        private ComboBox _cboTarget;
        private Button _btnRefreshTarget;
        private ComboBox _cboMaxRows;
        private Button _btnDemoSql;
        private Button _btnPullAgentSql;
        private Button _btnAiWriteSql;

        private Button _btnRunAtCaret;
        private Button _btnPrevStep;
        private Button _btnNextStep;
        private CheckBox _chkLiveClick;
        private Button _btnExportExcel;
        private Button _btnCopyCutoffSql;
        private Label _lblCaretPos;

        private ListView _lvCheckpoints;
        private RichTextBox _rtbSql;
        private Label _lblExecSummary;
        private TextBox _txtCutoffSql;
        private DataGridView _dgvResult;
        private Label _lblColStats;

        private SqlAnalysisPlan _currentPlan = new SqlAnalysisPlan();
        private readonly Dictionary<string, int> _visitedRowCounts = new Dictionary<string, int>(StringComparer.Ordinal);
        private int _previousStepRows = -1;
        private int _currentTreeIdx = -1;
        private bool _isUpdatingHighlight;
        private bool _suppressSelectionClick;
        private int _querySeq;
        private string _tempExcelSqlitePath = "";
        private string _excelSchemaCacheText = "";
        private SqlStepExecResult _lastResult;
        private System.Windows.Forms.Timer _parseDebounceTimer;

        public SqlStepDebuggerControl(CoreEngineController controller, Excel.Application app, Action<string> statusCallback)
        {
            _controller = controller;
            _excelApp = app;
            _statusCallback = statusCallback;
            Dock = DockStyle.Fill;
            BackColor = Color.FromArgb(248, 250, 252);
            BuildUi();
            PopulateTargetsForSelectedSource();
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                if (_parseDebounceTimer != null)
                {
                    _parseDebounceTimer.Stop();
                    _parseDebounceTimer.Dispose();
                    _parseDebounceTimer = null;
                }
                CleanupTempSqlite();
            }
            base.Dispose(disposing);
        }

        private void CleanupTempSqlite()
        {
            if (!string.IsNullOrEmpty(_tempExcelSqlitePath))
            {
                try { if (File.Exists(_tempExcelSqlitePath)) File.Delete(_tempExcelSqlitePath); } catch { }
                _tempExcelSqlitePath = "";
            }
        }

        private void BuildUi()
        {
            Size = new Size(1060, 620);
            // Top bar 1: Data Source & AI/Template Helpers (auto-wrapping so zero clipping on resize)
            FlowLayoutPanel barSource = new FlowLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                WrapContents = true,
                BackColor = Color.White,
                Padding = new Padding(8, 5, 8, 4)
            };

            Label lSrc = new Label { Text = "数据源:", AutoSize = true, Margin = new Padding(0, 5, 4, 0), Font = new Font("Microsoft YaHei UI", 8.8f, FontStyle.Bold), ForeColor = Color.FromArgb(30, 41, 59) };
            _cboSource = new ComboBox { Width = 130, DropDownStyle = ComboBoxStyle.DropDownList, Margin = new Padding(0, 1, 6, 0) };
            _cboSource.Items.AddRange(new object[] { "MySQL 实时库", "当前 Excel 工作簿", "SQLite 文件" });
            _cboSource.SelectedIndex = 0;

            Label lTgt = new Label { Text = "库/文件:", AutoSize = true, Margin = new Padding(2, 5, 4, 0) };
            _cboTarget = new ComboBox { Width = 165, DropDownStyle = ComboBoxStyle.DropDown, Margin = new Padding(0, 1, 4, 0) };

            _btnRefreshTarget = MakeToolBtn("↻ 刷新", Color.FromArgb(241, 245, 249), Color.FromArgb(15, 23, 42), 62);

            Label lLim = new Label { Text = "上限:", AutoSize = true, Margin = new Padding(4, 5, 3, 0) };
            _cboMaxRows = new ComboBox { Width = 62, DropDownStyle = ComboBoxStyle.DropDownList, Margin = new Padding(0, 1, 6, 0) };
            _cboMaxRows.Items.AddRange(new object[] { "100", "200", "500", "2000" });
            _cboMaxRows.SelectedIndex = 1;

            _btnDemoSql = MakeToolBtn("≡ 示例SQL", Color.FromArgb(224, 242, 254), Color.FromArgb(7, 89, 133), 82);
            _btnPullAgentSql = MakeToolBtn("⇄ 对话SQL", Color.FromArgb(237, 233, 254), Color.FromArgb(91, 33, 182), 84);
            _btnAiWriteSql = MakeToolBtn("✦ AI写SQL", Color.FromArgb(109, 40, 217), Color.White, 84);

            barSource.Controls.AddRange(new Control[] { lSrc, _cboSource, lTgt, _cboTarget, _btnRefreshTarget, lLim, _cboMaxRows, _btnDemoSql, _btnPullAgentSql, _btnAiWriteSql });

            // Top bar 2: Positional Stepping & Export Actions
            FlowLayoutPanel barAction = new FlowLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                WrapContents = true,
                BackColor = Color.FromArgb(241, 245, 249),
                Padding = new Padding(8, 4, 8, 4)
            };

            _btnRunAtCaret = MakeToolBtn("◎ 查截止光标位置 (F5)", Color.FromArgb(24, 90, 189), Color.White, 156);
            _btnRunAtCaret.Font = new Font("Microsoft YaHei UI", 8.6f, FontStyle.Bold);
            _btnPrevStep = MakeToolBtn("◀ 上一步", Color.White, Color.FromArgb(30, 41, 59), 74);
            _btnNextStep = MakeToolBtn("▶ 下一步", Color.White, Color.FromArgb(30, 41, 59), 74);

            _chkLiveClick = new CheckBox
            {
                Text = "⚡ 点击位置即查",
                Checked = true,
                AutoSize = true,
                Margin = new Padding(6, 5, 8, 0),
                ForeColor = Color.FromArgb(15, 23, 42)
            };

            _btnExportExcel = MakeToolBtn("⊞ 写入Excel对账表", Color.FromArgb(209, 250, 229), Color.FromArgb(6, 78, 59), 124);
            _btnCopyCutoffSql = MakeToolBtn("≡ 复制截止SQL", Color.White, Color.FromArgb(51, 65, 85), 104);
            _lblCaretPos = new Label
            {
                Text = "行 1, 列 1",
                AutoSize = true,
                Margin = new Padding(6, 6, 0, 0),
                ForeColor = Color.FromArgb(71, 85, 105),
                Font = new Font("Microsoft YaHei UI", 8.2f)
            };

            barAction.Controls.AddRange(new Control[] { _btnRunAtCaret, _btnPrevStep, _btnNextStep, _chkLiveClick, _btnExportExcel, _btnCopyCutoffSql, _lblCaretPos });

            // Split Main: Left Outline Tree | Right (Top Editor / Bottom Grid)
            SplitContainer splitMain = new SplitContainer
            {
                Size = new Size(1060, 540),
                Dock = DockStyle.Fill,
                Orientation = Orientation.Vertical,
                SplitterWidth = 5,
                Panel1MinSize = 60,
                Panel2MinSize = 100
            };

            Label lblLeftHdr = new Label
            {
                Text = "  SQL 计算节点大纲（点击即查截止该处数据）",
                Dock = DockStyle.Top,
                Height = 26,
                TextAlign = ContentAlignment.MiddleLeft,
                BackColor = Color.FromArgb(226, 232, 240),
                ForeColor = Color.FromArgb(15, 23, 42),
                Font = new Font("Microsoft YaHei UI", 8.4f, FontStyle.Bold)
            };

            _lvCheckpoints = new ListView
            {
                Dock = DockStyle.Fill,
                View = View.Details,
                FullRowSelect = true,
                HideSelection = false,
                GridLines = true,
                MultiSelect = false,
                Font = new Font("Microsoft YaHei UI", 8.5f),
                BackColor = Color.White
            };
            _lvCheckpoints.Columns.Add("#", 28);
            _lvCheckpoints.Columns.Add("行", 36);
            _lvCheckpoints.Columns.Add("计算位置 / 子句", 206);
            _lvCheckpoints.Columns.Add("行数", 54);
            splitMain.Panel1.Controls.Add(_lvCheckpoints);
            splitMain.Panel1.Controls.Add(lblLeftHdr);

            SplitContainer splitRight = new SplitContainer
            {
                Size = new Size(760, 540),
                Dock = DockStyle.Fill,
                Orientation = Orientation.Horizontal,
                SplitterWidth = 5,
                Panel1MinSize = 60,
                Panel2MinSize = 80
            };

            _rtbSql = new RichTextBox
            {
                Dock = DockStyle.Fill,
                Font = new Font("Consolas", 10.2f),
                WordWrap = false,
                AcceptsTab = true,
                DetectUrls = false,
                ScrollBars = RichTextBoxScrollBars.Both,
                BackColor = Color.White,
                ForeColor = Color.FromArgb(15, 23, 42),
                HideSelection = false
            };
            splitRight.Panel1.Controls.Add(_rtbSql);

            // Result panel (Top info + cutoff SQL preview | Center DataGridView | Bottom stats bar)
            Panel resTop = new Panel { Dock = DockStyle.Top, Height = 64, BackColor = Color.FromArgb(248, 250, 252), Padding = new Padding(6, 4, 6, 4) };
            _lblExecSummary = new Label
            {
                Dock = DockStyle.Top,
                Height = 22,
                Text = "提示：点击左侧任意【计算节点】或在 SQL 代码中点击任意行/位置后按 F5，即可立即查看截止该位置的真实数据。",
                Font = new Font("Microsoft YaHei UI", 8.6f, FontStyle.Bold),
                ForeColor = Color.FromArgb(24, 90, 189),
                AutoEllipsis = true,
                TextAlign = ContentAlignment.MiddleLeft
            };
            _txtCutoffSql = new TextBox
            {
                Dock = DockStyle.Fill,
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Vertical,
                BackColor = Color.FromArgb(241, 245, 249),
                ForeColor = Color.FromArgb(51, 65, 85),
                Font = new Font("Consolas", 8.4f),
                Text = ""
            };
            resTop.Controls.Add(_txtCutoffSql);
            resTop.Controls.Add(_lblExecSummary);

            _dgvResult = new DataGridView
            {
                Dock = DockStyle.Fill,
                ReadOnly = true,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                AllowUserToOrderColumns = false,
                BackgroundColor = Color.White,
                BorderStyle = BorderStyle.FixedSingle,
                ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.AutoSize,
                RowHeadersWidth = 46,
                SelectionMode = DataGridViewSelectionMode.CellSelect,
                Font = new Font("Microsoft YaHei UI", 8.8f),
                EnableHeadersVisualStyles = false
            };
            _dgvResult.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(219, 234, 254);
            _dgvResult.ColumnHeadersDefaultCellStyle.ForeColor = Color.FromArgb(15, 59, 102);
            _dgvResult.ColumnHeadersDefaultCellStyle.Font = new Font("Microsoft YaHei UI", 8.8f, FontStyle.Bold);
            _dgvResult.AlternatingRowsDefaultCellStyle.BackColor = Color.FromArgb(248, 250, 252);

            _lblColStats = new Label
            {
                Dock = DockStyle.Bottom,
                Height = 26,
                BackColor = Color.FromArgb(15, 23, 42),
                ForeColor = Color.FromArgb(167, 243, 208),
                Font = new Font("Microsoft YaHei UI", 8.6f),
                TextAlign = ContentAlignment.MiddleLeft,
                AutoEllipsis = true,
                Text = "  数据核对统计：查询后点击任意列或单元格，实时计算 非空 / 空值 / 去重 / SUM / AVG / MIN / MAX"
            };

            splitRight.Panel2.Controls.Add(_dgvResult);
            splitRight.Panel2.Controls.Add(resTop);
            splitRight.Panel2.Controls.Add(_lblColStats);

            splitMain.Panel2.Controls.Add(splitRight);

            Controls.Add(splitMain);
            Controls.Add(barAction);
            Controls.Add(barSource);

            bool appliedInitialSplit = false;
            EventHandler applySplitDistances = delegate
            {
                try
                {
                    if (splitMain.Width > 420)
                    {
                        splitMain.SplitterDistance = Math.Max(splitMain.Panel1MinSize, Math.Min(splitMain.Width - splitMain.Panel2MinSize, 336));
                    }
                    if (splitRight.Height > 260)
                    {
                        splitRight.SplitterDistance = Math.Max(splitRight.Panel1MinSize, Math.Min(splitRight.Height - splitRight.Panel2MinSize, 225));
                        appliedInitialSplit = true;
                    }
                }
                catch { }
            };
            HandleCreated += applySplitDistances;
            SizeChanged += delegate { if (!appliedInitialSplit) applySplitDistances(null, EventArgs.Empty); };

            _parseDebounceTimer = new System.Windows.Forms.Timer { Interval = 300 };
            _parseDebounceTimer.Tick += delegate
            {
                _parseDebounceTimer.Stop();
                RefreshPlanOnly();
            };

            WireEvents();
            LoadDemoSqlForCurrentSource(false);
        }

        private void WireEvents()
        {
            _cboSource.SelectedIndexChanged += delegate
            {
                PopulateTargetsForSelectedSource();
            };
            _cboTarget.SelectedIndexChanged += delegate
            {
                if (GetEngineMode() == "MYSQL") UpdateExcelOrDbSummaryHint("MYSQL");
            };
            _btnRefreshTarget.Click += delegate
            {
                PopulateTargetsForSelectedSource();
            };
            _btnDemoSql.Click += delegate
            {
                LoadDemoSqlForCurrentSource(true);
            };
            _btnPullAgentSql.Click += delegate
            {
                string latest = GeminiExcelMysqlAgent.GetLastCapturedSql();
                if (string.IsNullOrEmpty(latest))
                {
                    MessageBox.Show("AI 对话中暂未执行或输出过 SQL 语句，先帮您载入可立即核对的多步骤示例 SQL。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    LoadDemoSqlForCurrentSource(true);
                    return;
                }
                SetSqlAndInspect(latest, GeminiExcelMysqlAgent.GetLastCapturedSqlDb(), true);
            };
            _btnAiWriteSql.Click += delegate
            {
                PromptAiToGenerateSql();
            };

            _btnRunAtCaret.Click += delegate
            {
                LocateAndExecuteAtCaret(true);
            };
            _btnPrevStep.Click += delegate { StepCheckpoint(-1); };
            _btnNextStep.Click += delegate { StepCheckpoint(1); };

            _btnCopyCutoffSql.Click += delegate
            {
                if (!string.IsNullOrEmpty(_txtCutoffSql.Text))
                {
                    try { Clipboard.SetText(_txtCutoffSql.Text); } catch { }
                    _lblExecSummary.Text = "✓ 已复制当前截止位置 SQL 到剪贴板，可直接用于审计或外部核对。";
                }
            };
            _btnExportExcel.Click += delegate { ExportCurrentResultToExcel(); };

            _lvCheckpoints.SelectedIndexChanged += delegate
            {
                if (_suppressSelectionClick || _lvCheckpoints.SelectedItems.Count == 0) return;
                SqlCheckpoint cp = _lvCheckpoints.SelectedItems[0].Tag as SqlCheckpoint;
                if (cp == null) return;
                _currentTreeIdx = _lvCheckpoints.SelectedIndices[0];
                JumpCaretAndHighlightCheckpoint(cp, true);
                if (_chkLiveClick.Checked)
                {
                    ExecuteResolvedCheckpointAsync(cp, "");
                }
            };

            _rtbSql.TextChanged += delegate
            {
                if (_isUpdatingHighlight) return;
                _visitedRowCounts.Clear();
                _previousStepRows = -1;
                _parseDebounceTimer.Stop();
                _parseDebounceTimer.Start();
            };

            _rtbSql.MouseUp += delegate(object sender, MouseEventArgs e)
            {
                UpdateCaretLabel();
                if (!_chkLiveClick.Checked) return;
                if (e.Button != MouseButtons.Left) return;
                if (_rtbSql.SelectionLength > 0) return; // Don't hijack drag selection
                LocateAndExecuteAtCaret(false);
            };

            _rtbSql.KeyDown += delegate(object sender, KeyEventArgs e)
            {
                if (e.KeyCode == Keys.F5 || (e.Control && e.KeyCode == Keys.Enter))
                {
                    e.Handled = true;
                    e.SuppressKeyPress = true;
                    LocateAndExecuteAtCaret(true);
                }
            };
            _rtbSql.KeyUp += delegate
            {
                UpdateCaretLabel();
            };

            _dgvResult.CellEnter += delegate(object sender, DataGridViewCellEventArgs e)
            {
                if (e.ColumnIndex >= 0) UpdateColumnStatsBar(e.ColumnIndex);
            };
            _dgvResult.ColumnHeaderMouseClick += delegate(object sender, DataGridViewCellMouseEventArgs e)
            {
                if (e.ColumnIndex >= 0) UpdateColumnStatsBar(e.ColumnIndex);
            };
        }

        private Button MakeToolBtn(string text, Color bg, Color fg, int width)
        {
            Button b = new Button
            {
                Text = text,
                Width = width,
                Height = 26,
                FlatStyle = FlatStyle.Flat,
                BackColor = bg,
                ForeColor = fg,
                Font = new Font("Microsoft YaHei UI", 8.3f),
                Margin = new Padding(0, 1, 5, 0)
            };
            b.FlatAppearance.BorderColor = Color.FromArgb(203, 213, 225);
            return b;
        }

        private string GetEngineMode()
        {
            if (_cboSource.SelectedIndex == 1) return "EXCEL_WORKBOOK";
            if (_cboSource.SelectedIndex == 2) return "SQLITE";
            return "MYSQL";
        }

        private void PopulateTargetsForSelectedSource()
        {
            string mode = GetEngineMode();
            _cboTarget.Items.Clear();

            if (mode == "MYSQL")
            {
                AiLlmConfig cfg = AiOfficeAndCrossSheetEngine.LoadLlmConfig();
                string defDb = string.IsNullOrEmpty(cfg.MysqlDatabase) ? "" : cfg.MysqlDatabase;
                _cboTarget.DropDownStyle = ComboBoxStyle.DropDown;
                try
                {
                    MysqlTableResult dbs = GeminiExcelMysqlAgent.ExecuteMysqlQuery(cfg, "",
                        "SELECT SCHEMA_NAME FROM INFORMATION_SCHEMA.SCHEMATA WHERE SCHEMA_NAME NOT IN ('information_schema','mysql','performance_schema','sys') ORDER BY SCHEMA_NAME;");
                    if (dbs.Ok)
                    {
                        for (int i = 0; i < dbs.Rows.Count; i++)
                        {
                            if (dbs.Rows[i].Length > 0) _cboTarget.Items.Add(dbs.Rows[i][0]);
                        }
                    }
                }
                catch { }
                if (!string.IsNullOrEmpty(defDb))
                {
                    if (!_cboTarget.Items.Contains(defDb)) _cboTarget.Items.Insert(0, defDb);
                    _cboTarget.Text = defDb;
                }
                else if (_cboTarget.Items.Count > 0)
                {
                    _cboTarget.SelectedIndex = 0;
                }
                _btnRefreshTarget.Text = "↻ 刷新库";
                UpdateExcelOrDbSummaryHint(mode);
            }
            else if (mode == "EXCEL_WORKBOOK")
            {
                _cboTarget.DropDownStyle = ComboBoxStyle.DropDownList;
                _btnRefreshTarget.Text = "↻ 同步表";
                List<string> summaries;
                string schemaCtx, err;
                string newDb = SqlStepExecutionService.SyncWorkbookToTempSqlite(_excelApp, _tempExcelSqlitePath, out summaries, out schemaCtx, out err);
                if (!string.IsNullOrEmpty(newDb))
                {
                    _tempExcelSqlitePath = newDb;
                    _excelSchemaCacheText = schemaCtx;
                    _cboTarget.Items.Add("工作簿映射: " + string.Join(", ", summaries.ToArray()));
                    _cboTarget.SelectedIndex = 0;
                    _lblExecSummary.ForeColor = Color.FromArgb(6, 95, 70);
                    _lblExecSummary.Text = "✓ 已将当前 Excel 工作簿同步为可 SQL 调试表：" + string.Join(", ", summaries.ToArray());
                }
                else
                {
                    _cboTarget.Items.Add("(工作簿同步失败)");
                    _cboTarget.SelectedIndex = 0;
                    _lblExecSummary.ForeColor = Color.FromArgb(185, 28, 28);
                    _lblExecSummary.Text = "⚠ " + err;
                }
            }
            else
            {
                _cboTarget.DropDownStyle = ComboBoxStyle.DropDown;
                _btnRefreshTarget.Text = "... 浏览";
                string[] sampleCandidates = new string[]
                {
                    Path.Combine(AppDomain.CurrentDomain.BaseDirectory, @"samples\analysis_demo.sqlite"),
                    Path.Combine(AppDomain.CurrentDomain.BaseDirectory, @"..\samples\analysis_demo.sqlite"),
                    Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), @"DatabaseAnalysisExcel\samples\analysis_demo.sqlite")
                };
                string sampleSq = "";
                for (int i = 0; i < sampleCandidates.Length; i++)
                {
                    if (File.Exists(sampleCandidates[i])) { sampleSq = sampleCandidates[i]; break; }
                }
                if (!string.IsNullOrEmpty(sampleSq))
                {
                    _cboTarget.Items.Add(sampleSq);
                    _cboTarget.Text = sampleSq;
                }
                else if (_btnRefreshTarget.Focused)
                {
                    BrowseSqliteFile();
                }
                if (_btnRefreshTarget.Focused) BrowseSqliteFile();
            }
        }

        private void BrowseSqliteFile()
        {
            using (OpenFileDialog ofd = new OpenFileDialog())
            {
                ofd.Filter = "SQLite 数据库 (*.sqlite;*.db;*.sqlite3)|*.sqlite;*.db;*.sqlite3|所有文件 (*.*)|*.*";
                ofd.Title = "选择要逐位调试 SQL 的 SQLite 数据库文件";
                if (ofd.ShowDialog() == DialogResult.OK)
                {
                    _cboTarget.Text = ofd.FileName;
                }
            }
        }

        private void UpdateExcelOrDbSummaryHint(string mode)
        {
            if (mode == "MYSQL")
            {
                AiLlmConfig cfg = AiOfficeAndCrossSheetEngine.LoadLlmConfig();
                string db = _cboTarget.Text.Trim();
                try
                {
                    MysqlTableResult tbls = GeminiExcelMysqlAgent.ExecuteMysqlQuery(cfg, db,
                        "SELECT TABLE_NAME FROM INFORMATION_SCHEMA.TABLES WHERE TABLE_SCHEMA = DATABASE() ORDER BY TABLE_NAME LIMIT 20;");
                    if (tbls.Ok && tbls.Rows.Count > 0)
                    {
                        List<string> ns = new List<string>();
                        for (int i = 0; i < tbls.Rows.Count; i++) ns.Add(tbls.Rows[i][0]);
                        _lblExecSummary.ForeColor = Color.FromArgb(24, 90, 189);
                        _lblExecSummary.Text = string.Format("✓ 已连接 MySQL 库 [{0}]，可用表/视图：{1}", db, string.Join(", ", ns.ToArray()));
                        return;
                    }
                }
                catch { }
            }
        }

        public void SetSqlAndInspect(string sql, string optionalMysqlDb, bool autoRunLastOrFirst)
        {
            if (!string.IsNullOrEmpty(optionalMysqlDb))
            {
                if (_cboSource.SelectedIndex != 0) _cboSource.SelectedIndex = 0;
                _cboTarget.Text = optionalMysqlDb;
            }
            _isUpdatingHighlight = true;
            _rtbSql.Text = sql ?? "";
            _isUpdatingHighlight = false;
            _visitedRowCounts.Clear();
            _previousStepRows = -1;
            RefreshPlanOnly();

            if (autoRunLastOrFirst && _currentPlan.TreeCheckpoints.Count > 0)
            {
                int targetIdx = _currentPlan.TreeCheckpoints.Count - 1;
                SelectTreeIndex(targetIdx, true);
            }
        }

        public void LoadDemoSqlForCurrentSource(bool autoRun)
        {
            string mode = GetEngineMode();
            string demoSql;
            if (mode == "EXCEL_WORKBOOK" && _excelApp != null && _excelApp.Workbooks.Count > 0)
            {
                demoSql = BuildDemoSqlForExcelWorkbook();
            }
            else if (mode == "SQLITE" && File.Exists(_cboTarget.Text.Trim()))
            {
                demoSql = BuildDemoSqlForSqlite(_cboTarget.Text.Trim());
            }
            else
            {
                demoSql = BuildDemoSqlForMysql(_cboTarget.Text.Trim());
            }

            _isUpdatingHighlight = true;
            _rtbSql.Text = demoSql;
            _isUpdatingHighlight = false;
            _visitedRowCounts.Clear();
            _previousStepRows = -1;
            RefreshPlanOnly();

            if (autoRun && _currentPlan.TreeCheckpoints.Count > 0)
            {
                SelectTreeIndex(0, true);
            }
        }

        private string BuildDemoSqlForMysql(string dbName)
        {
            AiLlmConfig cfg = AiOfficeAndCrossSheetEngine.LoadLlmConfig();
            string db = string.IsNullOrEmpty(dbName) ? (cfg.MysqlDatabase ?? "sap_ao_db") : dbName;
            // Inspect if sap_ao_db.test1 exists so the demo is 100% executable out-of-the-box
            try
            {
                MysqlTableResult tCheck = GeminiExcelMysqlAgent.ExecuteMysqlQuery(cfg, db,
                    "SELECT TABLE_NAME FROM INFORMATION_SCHEMA.TABLES WHERE TABLE_SCHEMA = DATABASE() AND TABLE_NAME IN ('test1','v_test1_region_summary');");
                bool hasTest1 = false;
                bool hasView = false;
                if (tCheck.Ok)
                {
                    for (int i = 0; i < tCheck.Rows.Count; i++)
                    {
                        if (string.Equals(tCheck.Rows[i][0], "test1", StringComparison.OrdinalIgnoreCase)) hasTest1 = true;
                        if (string.Equals(tCheck.Rows[i][0], "v_test1_region_summary", StringComparison.OrdinalIgnoreCase)) hasView = true;
                    }
                }
                if (hasTest1)
                {
                    string joinPart = hasView
                        ? "LEFT JOIN v_test1_region_summary v ON r.region = v.region\r\n"
                        : "";
                    string viewCol = hasView ? ",\r\n       v.order_count AS view_total_orders" : "";
                    return
                        "-- 提示：点击左侧【计算节点】，或点击下面任意一行 SQL（按 F5 / 开启自动即查）即可查看截止该位置的数据！\r\n" +
                        "WITH base_orders AS (\r\n" +
                        "    SELECT id, order_no, region, department, product_category,\r\n" +
                        "           sales_amount, profit_amount, order_status, order_month\r\n" +
                        "    FROM test1\r\n" +
                        "    WHERE order_status = '已回款'\r\n" +
                        "      AND sales_amount >= 80000\r\n" +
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
                        "       ROUND(r.sum_profit / NULLIF(r.sum_sales, 0) * 100, 2) AS margin_pct" + viewCol + "\r\n" +
                        "FROM region_agg r\r\n" +
                        joinPart +
                        "WHERE r.sum_sales > 100000\r\n" +
                        "ORDER BY r.sum_sales DESC;";
                }

                // Fallback to first table available in selected DB
                MysqlTableResult anyT = GeminiExcelMysqlAgent.ExecuteMysqlQuery(cfg, db,
                    "SELECT TABLE_NAME FROM INFORMATION_SCHEMA.TABLES WHERE TABLE_SCHEMA = DATABASE() ORDER BY TABLE_NAME LIMIT 1;");
                if (anyT.Ok && anyT.Rows.Count > 0)
                {
                    string tbl = anyT.Rows[0][0];
                    return string.Format(
                        "WITH src_data AS (\r\n    SELECT * FROM `{0}`\r\n)\r\nSELECT * FROM src_data\r\nLIMIT 50;", tbl);
                }
            }
            catch { }

            return
                "WITH sample_cte AS (\r\n" +
                "    SELECT 1 AS id, '华东' AS region, 128000 AS sales, 42000 AS profit\r\n" +
                "    UNION ALL SELECT 2, '华南', 96000, 31000\r\n" +
                "    UNION ALL SELECT 3, '华东', 85000, 26000\r\n" +
                ")\r\n" +
                "SELECT region,\r\n" +
                "       COUNT(*) AS cnt,\r\n" +
                "       SUM(sales) AS total_sales,\r\n" +
                "       ROUND(SUM(profit) * 100.0 / SUM(sales), 2) AS margin_pct\r\n" +
                "FROM sample_cte\r\n" +
                "WHERE sales > 80000\r\n" +
                "GROUP BY region\r\n" +
                "ORDER BY total_sales DESC;";
        }

        private string BuildDemoSqlForSqlite(string dbPath)
        {
            try
            {
                List<string> tbls = DataProvidersAndGovernance.ListSqliteTables(dbPath);
                if (tbls.Count > 0)
                {
                    return string.Format("WITH raw_tbl AS (\r\n    SELECT * FROM \"{0}\"\r\n)\r\nSELECT * FROM raw_tbl\r\nLIMIT 50;", tbls[0]);
                }
            }
            catch { }
            return "SELECT sqlite_version() AS ver;";
        }

        private string BuildDemoSqlForExcelWorkbook()
        {
            try
            {
                if (_excelApp != null && _excelApp.Workbooks.Count > 0)
                {
                    foreach (Excel.Worksheet ws in _excelApp.ActiveWorkbook.Worksheets)
                    {
                        SheetSchemaInfo sc = AiOfficeAndCrossSheetEngine.InspectSheetSchema(ws);
                        if (sc != null && sc.Columns.Count >= 2)
                        {
                            string dimCol = sc.Columns[0].HeaderName;
                            string valCol = sc.Columns[sc.Columns.Count - 1].HeaderName;
                            for (int i = 0; i < sc.Columns.Count; i++) { if (!sc.Columns[i].IsMostlyNumeric) { dimCol = sc.Columns[i].HeaderName; break; } }
                            for (int i = 0; i < sc.Columns.Count; i++) { if (sc.Columns[i].IsMostlyNumeric) { valCol = sc.Columns[i].HeaderName; break; } }
                            return string.Format(
                                "WITH sheet_src AS (\r\n" +
                                "    SELECT *\r\n" +
                                "    FROM \"{0}\"\r\n" +
                                "    WHERE \"{1}\" IS NOT NULL\r\n" +
                                ")\r\n" +
                                "SELECT \"{1}\",\r\n" +
                                "       COUNT(*) AS row_cnt,\r\n" +
                                "       SUM(CAST(\"{2}\" AS REAL)) AS total_val\r\n" +
                                "FROM sheet_src\r\n" +
                                "GROUP BY \"{1}\"\r\n" +
                                "ORDER BY total_val DESC;",
                                ws.Name, dimCol, valCol);
                        }
                    }
                }
            }
            catch { }
            return "SELECT 1 AS demo;";
        }

        private void PromptAiToGenerateSql()
        {
            Form promptDlg = new Form
            {
                Text = "✦ AI 智能生成可逐位对数 SQL",
                Width = 520,
                Height = 230,
                StartPosition = FormStartPosition.CenterParent,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                MaximizeBox = false,
                MinimizeBox = false,
                Font = new Font("Microsoft YaHei UI", 9f)
            };
            Label lbl = new Label { Text = "请描述您要核对的统计需求（将自动结合当前数据源表结构生成含 CTE / 分步过滤的 SQL）：", Left = 14, Top = 12, Width = 478, Height = 22 };
            TextBox txtAsk = new TextBox
            {
                Left = 14, Top = 38, Width = 478, Height = 100, Multiline = true, ScrollBars = ScrollBars.Vertical,
                Text = "按大区统计已回款订单数量、总销售额、总利润与利润率，并与汇总视图关联对比差异"
            };
            Button btnOk = new Button { Text = "✦ 生成 SQL 并解析对数节点", DialogResult = DialogResult.OK, Left = 240, Top = 148, Width = 175, Height = 32, BackColor = Color.FromArgb(109, 40, 217), ForeColor = Color.White, FlatStyle = FlatStyle.Flat };
            Button btnCancel = new Button { Text = "取消", DialogResult = DialogResult.Cancel, Left = 422, Top = 148, Width = 70, Height = 32 };
            promptDlg.Controls.AddRange(new Control[] { lbl, txtAsk, btnOk, btnCancel });
            if (promptDlg.ShowDialog(this) != DialogResult.OK) return;

            string req = txtAsk.Text.Trim();
            if (req.Length == 0) return;

            AiLlmConfig cfg = AiOfficeAndCrossSheetEngine.LoadLlmConfig();
            if (!cfg.Enabled || string.IsNullOrEmpty((cfg.ApiKey ?? "").Trim()))
            {
                MessageBox.Show("尚未配置大模型 API Key，请先在右上角【⚙ API与MySQL设置】配置，或直接使用【≡ 示例SQL】。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            _lblExecSummary.ForeColor = Color.FromArgb(109, 40, 217);
            _lblExecSummary.Text = "[...] Gemini 正在结合实时表结构生成结构化 SQL...";
            Application.DoEvents();

            string dummyMode;
            EnsureActiveTargetForExecution(out dummyMode);
            string mode = GetEngineMode();
            string schemaInfo = mode == "EXCEL_WORKBOOK"
                ? ("当前方言：SQLite 3.50（表为当前Excel工作簿各Sheet）\n" + _excelSchemaCacheText)
                : GeminiExcelMysqlAgent.BuildLiveMysqlSchemaContext(cfg);

            string sys = "你是资深企业级数据分析与 SQL 审计专家。请根据给定库表结构与用户需求，编写一段结构清晰、方便按 WITH CTE / FROM / JOIN / WHERE / GROUP BY / ORDER BY 逐位置调试对数的只读 SELECT/WITH SQL。\n" +
                         "严格只返回纯 SQL 代码文本，不要包含 markdown ``` 包裹或额外解释文字。";
            string usedMdl, err;
            string sqlOut = GeminiExcelMysqlAgent.CallLlmText(cfg, sys, schemaInfo + "\n\n用户需求：" + req, false, out usedMdl, out err);
            if (!string.IsNullOrEmpty(err))
            {
                _lblExecSummary.ForeColor = Color.FromArgb(185, 28, 28);
                _lblExecSummary.Text = "❌ AI 生成 SQL 失败：" + err;
                return;
            }
            string cleaned = (sqlOut ?? "").Trim();
            if (cleaned.StartsWith("```"))
            {
                int nl = cleaned.IndexOf('\n');
                if (nl > 0) cleaned = cleaned.Substring(nl + 1);
                if (cleaned.EndsWith("```")) cleaned = cleaned.Substring(0, cleaned.Length - 3);
                cleaned = cleaned.Trim();
            }
            SetSqlAndInspect(cleaned, _cboTarget.Text.Trim(), true);
        }

        private void RefreshPlanOnly()
        {
            _currentPlan = SqlCheckpointEngine.Parse(_rtbSql.Text ?? "");
            _suppressSelectionClick = true;
            try
            {
                _lvCheckpoints.BeginUpdate();
                _lvCheckpoints.Items.Clear();
                for (int i = 0; i < _currentPlan.TreeCheckpoints.Count; i++)
                {
                    SqlCheckpoint cp = _currentPlan.TreeCheckpoints[i];
                    ListViewItem lvi = new ListViewItem((i + 1).ToString(CultureInfo.InvariantCulture));
                    lvi.SubItems.Add("L" + cp.Line);
                    string indent = new string(' ', cp.IndentLevel * 2);
                    lvi.SubItems.Add(indent + cp.Label);
                    int cachedRows;
                    lvi.SubItems.Add(_visitedRowCounts.TryGetValue(cp.Id, out cachedRows) ? cachedRows.ToString(CultureInfo.InvariantCulture) : "-");
                    lvi.Tag = cp;
                    if (!cp.IsExecutable) lvi.ForeColor = Color.FromArgb(185, 28, 28);
                    else if (cp.Category == "CTE" || cp.Category == "FINAL") lvi.Font = new Font(_lvCheckpoints.Font, FontStyle.Bold);
                    _lvCheckpoints.Items.Add(lvi);
                }
            }
            finally
            {
                _lvCheckpoints.EndUpdate();
                _suppressSelectionClick = false;
            }
            UpdateCaretLabel();
        }

        private void UpdateCaretLabel()
        {
            if (_currentPlan == null) return;
            int line, col;
            _currentPlan.GetLineColFromOffset(_rtbSql.SelectionStart, out line, out col);
            _lblCaretPos.Text = string.Format("行 {0}, 列 {1}", line, col);
        }

        private void StepCheckpoint(int delta)
        {
            if (_currentPlan.TreeCheckpoints.Count == 0) RefreshPlanOnly();
            if (_currentPlan.TreeCheckpoints.Count == 0) return;
            int nextIdx = _currentTreeIdx < 0 ? 0 : (_currentTreeIdx + delta);
            nextIdx = Math.Max(0, Math.Min(_currentPlan.TreeCheckpoints.Count - 1, nextIdx));
            SelectTreeIndex(nextIdx, true);
        }

        private void SelectTreeIndex(int treeIdx, bool executeNow)
        {
            if (treeIdx < 0 || treeIdx >= _lvCheckpoints.Items.Count) return;
            _suppressSelectionClick = true;
            try
            {
                _lvCheckpoints.SelectedItems.Clear();
                _lvCheckpoints.Items[treeIdx].Selected = true;
                _lvCheckpoints.Items[treeIdx].EnsureVisible();
                _currentTreeIdx = treeIdx;
            }
            finally
            {
                _suppressSelectionClick = false;
            }

            SqlCheckpoint cp = _lvCheckpoints.Items[treeIdx].Tag as SqlCheckpoint;
            if (cp == null) return;
            JumpCaretAndHighlightCheckpoint(cp, true);
            if (executeNow)
            {
                ExecuteResolvedCheckpointAsync(cp, "");
            }
        }

        public void LocateAndExecuteAtCaret(bool forceRunEvenOnSelection)
        {
            _parseDebounceTimer.Stop();
            RefreshPlanOnly();

            int caret = _rtbSql.SelectionStart;
            string selectedText = _rtbSql.SelectedText ?? "";

            if (selectedText.Trim().Length >= 6)
            {
                string unwrapped = selectedText.Trim();
                if (unwrapped.StartsWith("(") && unwrapped.EndsWith(")")) unwrapped = unwrapped.Substring(1, unwrapped.Length - 2).Trim();
                string rsn;
                if (SqlCheckpointEngine.IsSafeReadOnlyQuery(unwrapped, out rsn))
                {
                    ExecuteAtCaretRawAsync(caret, selectedText, "选中代码片段查询");
                    return;
                }
                else if (!forceRunEvenOnSelection)
                {
                    return;
                }
            }

            SqlCheckpoint cp = _currentPlan.FindCheckpointAtOffset(caret);
            if (cp == null)
            {
                _lblExecSummary.ForeColor = Color.FromArgb(185, 28, 28);
                _lblExecSummary.Text = "⚠ 未能识别当前光标所在的 SQL 计算位置，请检查 SQL 语法。";
                return;
            }

            // Sync tree selection to matching/enclosing tree node
            int matchTreeIdx = -1;
            for (int i = 0; i < _lvCheckpoints.Items.Count; i++)
            {
                if (ReferenceEquals(_lvCheckpoints.Items[i].Tag, cp)) { matchTreeIdx = i; break; }
            }
            if (matchTreeIdx >= 0)
            {
                _suppressSelectionClick = true;
                try
                {
                    _lvCheckpoints.SelectedItems.Clear();
                    _lvCheckpoints.Items[matchTreeIdx].Selected = true;
                    _lvCheckpoints.Items[matchTreeIdx].EnsureVisible();
                    _currentTreeIdx = matchTreeIdx;
                }
                finally
                {
                    _suppressSelectionClick = false;
                }
            }

            JumpCaretAndHighlightCheckpoint(cp, false);
            ExecuteResolvedCheckpointAsync(cp, "");
        }

        private void JumpCaretAndHighlightCheckpoint(SqlCheckpoint cp, bool moveCaretToStart)
        {
            if (cp == null || _rtbSql.IsDisposed) return;
            int textLen = _rtbSql.TextLength;
            int savedStart = moveCaretToStart ? Math.Min(cp.StartOffset, textLen) : _rtbSql.SelectionStart;
            int savedLen = moveCaretToStart ? 0 : _rtbSql.SelectionLength;

            _isUpdatingHighlight = true;
            POINT scrollPos = new POINT();
            try
            {
                SendMessage(_rtbSql.Handle, WM_SETREDRAW, IntPtr.Zero, IntPtr.Zero);
                SendMessage(_rtbSql.Handle, EM_GETSCROLLPOS, IntPtr.Zero, ref scrollPos);

                _rtbSql.Select(0, textLen);
                _rtbSql.SelectionBackColor = Color.White;
                _rtbSql.SelectionColor = Color.FromArgb(15, 23, 42);
                _rtbSql.SelectionFont = _rtbSql.Font;

                if (cp.IsExecutable)
                {
                    int sStart = Math.Max(0, Math.Min(cp.ScopeStartOffset, textLen));
                    int sEnd = Math.Max(sStart, Math.Min(cp.EndOffset, textLen));
                    if (cp.Category != "SELECT_COL" && sEnd > sStart)
                    {
                        _rtbSql.Select(sStart, sEnd - sStart);
                        _rtbSql.SelectionBackColor = Color.FromArgb(224, 242, 254); // Soft sky active cutoff span
                    }

                    // Dim remainder inside statement scope after cutoff (when non-SELECT_COL)
                    int stmtEnd = Math.Max(sEnd, Math.Min(cp.ScopeEndOffset, textLen));
                    if (cp.Category != "SELECT_COL" && textLen > sEnd)
                    {
                        _rtbSql.Select(sEnd, textLen - sEnd);
                        _rtbSql.SelectionColor = Color.FromArgb(148, 163, 184);
                    }

                    int hStart = Math.Max(0, Math.Min(cp.StartOffset, textLen));
                    int hEnd = Math.Max(hStart, Math.Min(cp.EndOffset, textLen));
                    if (hEnd > hStart)
                    {
                        _rtbSql.Select(hStart, hEnd - hStart);
                        _rtbSql.SelectionBackColor = Color.FromArgb(254, 240, 138); // Warm amber exact focus node
                        _rtbSql.SelectionColor = Color.FromArgb(15, 23, 42);
                        _rtbSql.SelectionFont = new Font(_rtbSql.Font, FontStyle.Bold);
                    }
                }

                _rtbSql.Select(savedStart, savedLen);
                SendMessage(_rtbSql.Handle, EM_SETSCROLLPOS, IntPtr.Zero, ref scrollPos);
                if (moveCaretToStart) _rtbSql.ScrollToCaret();
            }
            catch { }
            finally
            {
                SendMessage(_rtbSql.Handle, WM_SETREDRAW, (IntPtr)1, IntPtr.Zero);
                _rtbSql.Invalidate(true);
                _rtbSql.Update();
                _isUpdatingHighlight = false;
            }
            UpdateCaretLabel();
        }

        private string EnsureActiveTargetForExecution(out string engineMode)
        {
            engineMode = GetEngineMode();
            if (engineMode == "EXCEL_WORKBOOK")
            {
                if (string.IsNullOrEmpty(_tempExcelSqlitePath) || !File.Exists(_tempExcelSqlitePath))
                {
                    List<string> summaries;
                    string schemaCtx, err;
                    string db = SqlStepExecutionService.SyncWorkbookToTempSqlite(_excelApp, _tempExcelSqlitePath, out summaries, out schemaCtx, out err);
                    if (!string.IsNullOrEmpty(db))
                    {
                        _tempExcelSqlitePath = db;
                        _excelSchemaCacheText = schemaCtx;
                    }
                }
                return _tempExcelSqlitePath;
            }
            return _cboTarget.Text.Trim();
        }

        private int GetSelectedMaxRows()
        {
            int n = 200;
            int.TryParse(_cboMaxRows.Text, out n);
            return Math.Max(10, Math.Min(5000, n));
        }

        private void ExecuteResolvedCheckpointAsync(SqlCheckpoint cp, string selectedSql)
        {
            if (cp == null) return;
            ExecuteAtCaretRawAsync(cp.StartOffset, selectedSql, cp.Label);
        }

        private void ExecuteAtCaretRawAsync(int caretOffset, string selectedSql, string previewLabel)
        {
            string fullSql = _rtbSql.Text ?? "";
            string engineMode;
            string targetDbOrPath = EnsureActiveTargetForExecution(out engineMode);
            int maxRows = GetSelectedMaxRows();
            AiLlmConfig cfg = AiOfficeAndCrossSheetEngine.LoadLlmConfig();

            int mySeq = System.Threading.Interlocked.Increment(ref _querySeq);
            _lblExecSummary.ForeColor = Color.FromArgb(109, 40, 217);
            _lblExecSummary.Text = string.Format("[...] 正在执行截止位置 [{0}] 的数据查询...", previewLabel);

            System.Threading.ThreadPool.QueueUserWorkItem(delegate
            {
                SqlStepExecResult res = SqlStepExecutionService.ExecuteAtPosition(
                    fullSql, caretOffset, selectedSql, engineMode, targetDbOrPath, cfg, maxRows);

                if (IsDisposed || !IsHandleCreated) return;
                try
                {
                    BeginInvoke((MethodInvoker)delegate
                    {
                        if (mySeq != _querySeq || IsDisposed) return;
                        RenderQueryResult(res);
                    });
                }
                catch { }
            });
        }

        private void RenderQueryResult(SqlStepExecResult res)
        {
            _lastResult = res;
            _txtCutoffSql.Text = !string.IsNullOrEmpty(res.ExecutedSql) ? res.ExecutedSql : (res.CutoffSql ?? "");

            if (!res.Ok)
            {
                _lblExecSummary.ForeColor = Color.FromArgb(185, 28, 28);
                _lblExecSummary.Text = string.Format("❌ [{0}] 执行失败：{1}", res.CheckpointLabel, res.ErrorMessage);
                _dgvResult.Columns.Clear();
                _dgvResult.Rows.Clear();
                _lblColStats.Text = "  状态：请检查该位置 SQL 语法、表名或数据库连接设置。";
                return;
            }

            if (!string.IsNullOrEmpty(res.CheckpointId))
            {
                _visitedRowCounts[res.CheckpointId] = res.ReturnedRows;
                for (int i = 0; i < _lvCheckpoints.Items.Count; i++)
                {
                    SqlCheckpoint itemCp = _lvCheckpoints.Items[i].Tag as SqlCheckpoint;
                    if (itemCp != null && itemCp.Id == res.CheckpointId)
                    {
                        _lvCheckpoints.Items[i].SubItems[3].Text = res.TotalRows > res.ReturnedRows
                            ? (res.ReturnedRows + "+")
                            : res.ReturnedRows.ToString(CultureInfo.InvariantCulture);
                        break;
                    }
                }
            }

            string deltaStr = "";
            if (_previousStepRows >= 0)
            {
                int diff = res.ReturnedRows - _previousStepRows;
                deltaStr = string.Format(" | 较上次定位 {0}{1} 行", diff >= 0 ? "+" : "", diff);
            }
            _previousStepRows = res.ReturnedRows;

            string totalNote = (res.TotalRows > res.ReturnedRows)
                ? string.Format("预览 {0} 行（实际总计 {1:N0} 行）", res.ReturnedRows, res.TotalRows)
                : string.Format("共 {0} 行", res.ReturnedRows);

            _lblExecSummary.ForeColor = Color.FromArgb(6, 95, 70);
            _lblExecSummary.Text = string.Format("✓ [{0}]  L{1} | {2} × {3} 列{4} | 耗时 {5} ms",
                res.CheckpointLabel, res.Line, totalNote, res.Columns.Count, deltaStr, res.ElapsedMs);

            PopulateGridFromResult(res);
            if (_statusCallback != null)
            {
                _statusCallback(string.Format("◆ SQL核对 [{0}] -> {1} ({2}ms)", res.CheckpointLabel, totalNote, res.ElapsedMs));
            }
        }

        private void PopulateGridFromResult(SqlStepExecResult res)
        {
            _dgvResult.SuspendLayout();
            try
            {
                _dgvResult.Columns.Clear();
                _dgvResult.Rows.Clear();

                int focusColIdx = -1;
                for (int c = 0; c < res.Columns.Count; c++)
                {
                    string hName = res.Columns[c] ?? ("Col" + (c + 1));
                    DataGridViewTextBoxColumn col = new DataGridViewTextBoxColumn();
                    col.Name = "col_" + c; // Unique even when SELECT * JOIN returns duplicate field names
                    bool isFocus = !string.IsNullOrEmpty(res.FocusColumnName) &&
                                   string.Equals(hName.Trim(), res.FocusColumnName.Trim(), StringComparison.OrdinalIgnoreCase);
                    if (isFocus) focusColIdx = c;
                    col.HeaderText = isFocus ? ("★ " + hName) : hName;
                    col.SortMode = DataGridViewColumnSortMode.NotSortable;

                    // Compute clean column width from header and first 25 sample rows
                    int maxChars = col.HeaderText.Length + 2;
                    for (int r = 0; r < Math.Min(res.Rows.Count, 25); r++)
                    {
                        if (c < res.Rows[r].Length && res.Rows[r][c] != null)
                        {
                            maxChars = Math.Max(maxChars, Math.Min(36, res.Rows[r][c].Length + 2));
                        }
                    }
                    col.Width = Math.Max(78, Math.Min(260, maxChars * 8 + 16));
                    if (isFocus)
                    {
                        col.HeaderCell.Style.BackColor = Color.FromArgb(254, 243, 199);
                        col.HeaderCell.Style.ForeColor = Color.FromArgb(146, 64, 14);
                        col.DefaultCellStyle.BackColor = Color.FromArgb(255, 251, 235);
                    }
                    _dgvResult.Columns.Add(col);
                }

                for (int r = 0; r < res.Rows.Count; r++)
                {
                    string[] rowData = res.Rows[r];
                    object[] vals = new object[res.Columns.Count];
                    for (int c = 0; c < res.Columns.Count; c++)
                    {
                        string raw = c < rowData.Length ? (rowData[c] ?? "") : "";
                        vals[c] = raw == "NULL" ? "[NULL]" : raw;
                    }
                    int rowIdx = _dgvResult.Rows.Add(vals);
                    _dgvResult.Rows[rowIdx].HeaderCell.Value = (r + 1).ToString(CultureInfo.InvariantCulture);
                    for (int c = 0; c < res.Columns.Count; c++)
                    {
                        string raw = c < rowData.Length ? (rowData[c] ?? "") : "";
                        if (raw == "NULL")
                        {
                            _dgvResult.Rows[rowIdx].Cells[c].Style.ForeColor = Color.FromArgb(148, 163, 184);
                            _dgvResult.Rows[rowIdx].Cells[c].Style.Font = new Font(_dgvResult.Font, FontStyle.Italic);
                        }
                        else
                        {
                            double numCheck;
                            if (raw.Length < 12 && double.TryParse(raw, NumberStyles.Any, CultureInfo.InvariantCulture, out numCheck))
                            {
                                _dgvResult.Rows[rowIdx].Cells[c].Style.Alignment = DataGridViewContentAlignment.MiddleRight;
                            }
                        }
                    }
                }

                if (focusColIdx >= 0 && focusColIdx < _dgvResult.Columns.Count)
                {
                    try { _dgvResult.FirstDisplayedScrollingColumnIndex = Math.Max(0, focusColIdx - 1); } catch { }
                    UpdateColumnStatsBar(focusColIdx);
                }
                else
                {
                    // Auto profile first numeric column (or column 0)
                    int defaultStatCol = PickBestStatColumn(res);
                    if (defaultStatCol >= 0) UpdateColumnStatsBar(defaultStatCol);
                    else _lblColStats.Text = string.Format("  数据核对统计：当前共 {0} 行记录", res.Rows.Count);
                }
            }
            finally
            {
                _dgvResult.ResumeLayout();
            }
        }

        private static int PickBestStatColumn(SqlStepExecResult res)
        {
            if (res == null || res.Columns.Count == 0) return -1;
            for (int c = 0; c < res.Columns.Count; c++)
            {
                int numHits = 0;
                for (int r = 0; r < Math.Min(res.Rows.Count, 12); r++)
                {
                    if (c < res.Rows[r].Length)
                    {
                        double d;
                        string v = res.Rows[r][c] ?? "";
                        if (v != "NULL" && v.Length > 0 && v.Length < 12 && double.TryParse(v, NumberStyles.Any, CultureInfo.InvariantCulture, out d))
                            numHits++;
                    }
                }
                if (numHits >= 2 || (res.Rows.Count == 1 && numHits == 1)) return c;
            }
            return 0;
        }

        private void UpdateColumnStatsBar(int colIdx)
        {
            if (_lastResult == null || !_lastResult.Ok || colIdx < 0 || colIdx >= _lastResult.Columns.Count) return;
            string colName = _lastResult.Columns[colIdx];
            int total = _lastResult.Rows.Count;
            int nullCnt = 0;
            int nonNull = 0;
            HashSet<string> distinctSet = new HashSet<string>(StringComparer.Ordinal);
            int numCnt = 0;
            double sum = 0, min = double.MaxValue, max = double.MinValue;

            for (int r = 0; r < total; r++)
            {
                string raw = (colIdx < _lastResult.Rows[r].Length) ? (_lastResult.Rows[r][colIdx] ?? "") : "";
                if (raw.Length == 0 || raw == "NULL")
                {
                    nullCnt++;
                    continue;
                }
                nonNull++;
                distinctSet.Add(raw);
                double d;
                bool isLongId = raw.Length >= 12 && Regex.IsMatch(raw, @"^\d+$");
                if (!isLongId && double.TryParse(raw, NumberStyles.Any, CultureInfo.InvariantCulture, out d))
                {
                    numCnt++;
                    sum += d;
                    if (d < min) min = d;
                    if (d > max) max = d;
                }
            }

            string scopePrefix = (_lastResult.TotalRows > total)
                ? string.Format("列 [{0}]（按当前预览 {1}/{2:N0} 行统计）", colName, total, _lastResult.TotalRows)
                : string.Format("列 [{0}] 对数统计", colName);

            if (numCnt > 0)
            {
                double avg = sum / numCnt;
                _lblColStats.Text = string.Format(
                    "  {0}：行数={1} | 非空={2} | NULL/空={3} | 去重={4} | 合计(SUM)={5:N2} | 均值={6:N2} | 最小={7:N2} | 最大={8:N2}",
                    scopePrefix, total, nonNull, nullCnt, distinctSet.Count, sum, avg, min, max);
            }
            else
            {
                _lblColStats.Text = string.Format(
                    "  {0}：行数={1} | 非空={2} | NULL/空={3} | 去重值={4} 个",
                    scopePrefix, total, nonNull, nullCnt, distinctSet.Count);
            }
        }

        private void ExportCurrentResultToExcel()
        {
            if (_lastResult == null || !_lastResult.Ok || _lastResult.Columns.Count == 0)
            {
                MessageBox.Show("当前没有可写入 Excel 的查询结果，请先定位节点并查出数据。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            if (_excelApp == null) return;

            try
            {
                if (_controller != null)
                {
                    _controller.BeginCompoundUndo("SQL 核对导出: " + _lastResult.CheckpointLabel, true);
                }
                if (_excelApp.Workbooks.Count == 0) _excelApp.Workbooks.Add(Type.Missing);
                Excel.Workbook wb = _excelApp.ActiveWorkbook;
                string sheetTitle = AiOfficeAndCrossSheetEngine.SanitizeSheetName("SQL核对_" + _lastResult.CheckpointLabel);
                Excel.Worksheet ws = AiOfficeAndCrossSheetEngine.FindOrCreateSheet(wb, sheetTitle);

                int totalR = 1 + _lastResult.Rows.Count;
                int totalC = _lastResult.Columns.Count;
                object[,] mat = new object[totalR, totalC];

                for (int c = 0; c < totalC; c++) mat[0, c] = _lastResult.Columns[c];
                for (int r = 0; r < _lastResult.Rows.Count; r++)
                {
                    string[] rowArr = _lastResult.Rows[r];
                    for (int c = 0; c < totalC && c < rowArr.Length; c++)
                    {
                        string cellStr = rowArr[c] ?? "";
                        if (cellStr == "NULL" || cellStr.Length == 0)
                        {
                            mat[r + 1, c] = "";
                            continue;
                        }
                        double dVal;
                        bool isLongId = cellStr.Length >= 12 && Regex.IsMatch(cellStr, @"^\d+$");
                        if (!isLongId && double.TryParse(cellStr, NumberStyles.Any, CultureInfo.InvariantCulture, out dVal))
                        {
                            mat[r + 1, c] = dVal;
                        }
                        else
                        {
                            if (isLongId)
                            {
                                ws.Range[ExcelSheetRenderer.ToA1(2, c + 1), ExcelSheetRenderer.ToA1(totalR, c + 1)].NumberFormat = "@";
                            }
                            mat[r + 1, c] = cellStr;
                        }
                    }
                }

                Excel.Range rng = ws.Range["A1", ExcelSheetRenderer.ToA1(totalR, totalC)];
                rng.Value2 = mat;
                rng.Font.Name = "Microsoft YaHei UI";
                rng.Font.Size = 10;
                rng.Borders.LineStyle = Excel.XlLineStyle.xlContinuous;
                rng.Borders.Color = ColorTranslator.ToOle(Color.FromArgb(203, 213, 225));

                Excel.Range hdr = ws.Range["A1", ExcelSheetRenderer.ToA1(1, totalC)];
                hdr.Font.Bold = true;
                hdr.Interior.Color = ColorTranslator.ToOle(Color.FromArgb(219, 234, 254));
                hdr.Font.Color = ColorTranslator.ToOle(Color.FromArgb(15, 59, 102));

                AiOfficeAndCrossSheetEngine.AttachHoverLogicComment(
                    (Excel.Range)ws.Cells[1, 1],
                    string.Format("【SQL 逐位置核对快照】\r\n节点：{0} (第 {1} 行)\r\n行数：{2}\r\n【截止SQL】\r\n{3}",
                        _lastResult.CheckpointLabel, _lastResult.Line, _lastResult.Rows.Count, _lastResult.ExecutedSql));

                ws.Columns.AutoFit();
                ((Excel._Worksheet)ws).Activate();
                if (_controller != null) _controller.NotifyActiveSheetDataChanged();

                _lblExecSummary.ForeColor = Color.FromArgb(6, 95, 70);
                _lblExecSummary.Text = string.Format("✓ 已将 [{0}] 的 {1} 行核对结果写入工作表 [{2}]！", _lastResult.CheckpointLabel, _lastResult.Rows.Count, ws.Name);
            }
            catch (Exception ex)
            {
                MessageBox.Show("导出到 Excel 失败：" + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (_controller != null) _controller.EndCompoundUndo();
            }
        }
    }
}
