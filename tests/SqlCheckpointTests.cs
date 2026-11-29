using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Text;
using DataPrism.ExcelAddin;

namespace DataPrism.Tests
{
    public static class SqlCheckpointTests
    {
        private static int _passed = 0;
        private static int _failed = 0;

        private static void AssertTrue(string caseName, bool condition, string detail)
        {
            if (condition)
            {
                _passed++;
                Console.WriteLine("[PASS] {0} :: {1}", caseName, detail);
            }
            else
            {
                _failed++;
                Console.Error.WriteLine("[FAIL] {0} :: {1}", caseName, detail);
            }
        }

        private static void AssertEqual(string caseName, object actual, object expected, string context)
        {
            bool eq = Equals(actual, expected);
            if (!eq && actual != null && expected != null)
            {
                eq = string.Equals(Convert.ToString(actual), Convert.ToString(expected), StringComparison.Ordinal);
            }
            if (eq)
            {
                _passed++;
                Console.WriteLine("[PASS] {0} ({1})", caseName, actual);
            }
            else
            {
                _failed++;
                Console.Error.WriteLine("[FAIL] {0} | Expected='{1}' Actual='{2}' | {3}", caseName, expected, actual, context);
            }
        }

        private static string ResolveSampleSqlite()
        {
            string baseDir = AppDomain.CurrentDomain.BaseDirectory;
            string[] cands = new string[]
            {
                Path.Combine(baseDir, @"samples\analysis_demo.sqlite"),
                Path.Combine(baseDir, @"..\samples\analysis_demo.sqlite"),
                Path.Combine(baseDir, @"..\..\samples\analysis_demo.sqlite"),
                Path.Combine(Environment.CurrentDirectory, @"samples\analysis_demo.sqlite")
            };
            foreach (string c in cands)
            {
                string full = Path.GetFullPath(c);
                if (File.Exists(full)) return full;
            }
            return "";
        }

        private static string FindPythonWithSqlite()
        {
            string[] dirs = (Environment.GetEnvironmentVariable("PATH") ?? "").Split(Path.PathSeparator);
            List<string> candidates = new List<string>();
            foreach (string d in dirs)
            {
                if (string.IsNullOrEmpty(d)) continue;
                string p = Path.Combine(d.Trim(), "python.exe");
                if (File.Exists(p)) candidates.Add(p);
            }
            if (File.Exists(@"C:\Python314\python.exe")) candidates.Add(@"C:\Python314\python.exe");
            if (File.Exists(@"C:\Python312\python.exe")) candidates.Add(@"C:\Python312\python.exe");
            foreach (string exe in candidates)
            {
                try
                {
                    ProcessStartInfo psi = new ProcessStartInfo
                    {
                        FileName = exe,
                        Arguments = "-c \"import sqlite3; print('OK')\"",
                        RedirectStandardOutput = true,
                        RedirectStandardError = true,
                        UseShellExecute = false,
                        CreateNoWindow = true
                    };
                    using (Process proc = Process.Start(psi))
                    {
                        string outText = proc.StandardOutput.ReadToEnd();
                        proc.WaitForExit(3000);
                        if (proc.ExitCode == 0 && outText.Contains("OK")) return exe;
                    }
                }
                catch { }
            }
            return "";
        }

        private static string RunSqliteQueryJsonRows(string pythonExe, string dbPath, string sql)
        {
            string scriptPath = Path.Combine(Path.GetTempPath(), "dp_sqtest_" + Guid.NewGuid().ToString("N").Substring(0, 8) + ".py");
            string sqlPath = scriptPath + ".sql";
            string wrapperPy =
                "import sqlite3, sys\n" +
                "if hasattr(sys.stdout, 'reconfigure'): sys.stdout.reconfigure(encoding='utf-8')\n" +
                "if hasattr(sys.stderr, 'reconfigure'): sys.stderr.reconfigure(encoding='utf-8')\n" +
                "con = sqlite3.connect(sys.argv[1])\n" +
                "sql = open(sys.argv[2], encoding='utf-8').read()\n" +
                "cur = con.execute(sql)\n" +
                "cols = [d[0] for d in (cur.description or [])]\n" +
                "rows = cur.fetchall()\n" +
                "print('COLS=' + ','.join(cols))\n" +
                "print('ROWS=' + str(len(rows)))\n" +
                "for r in rows[:5]:\n" +
                "    print('ROW=' + '|'.join('NULL' if x is None else str(x) for x in r))\n";
            File.WriteAllText(scriptPath, wrapperPy, new UTF8Encoding(false));
            File.WriteAllText(sqlPath, sql, new UTF8Encoding(false));
            try
            {
                ProcessStartInfo psi = new ProcessStartInfo
                {
                    FileName = pythonExe,
                    Arguments = string.Format("\"{0}\" \"{1}\" \"{2}\"", scriptPath, dbPath, sqlPath),
                    RedirectStandardOutput = true,
                    RedirectStandardError = true,
                    StandardOutputEncoding = Encoding.UTF8,
                    StandardErrorEncoding = Encoding.UTF8,
                    UseShellExecute = false,
                    CreateNoWindow = true
                };
                psi.EnvironmentVariables["PYTHONIOENCODING"] = "utf-8";
                using (Process p = Process.Start(psi))
                {
                    string stdout = p.StandardOutput.ReadToEnd();
                    string stderr = p.StandardError.ReadToEnd();
                    p.WaitForExit(10000);
                    if (p.ExitCode != 0) throw new InvalidOperationException("SQLite exec failed: " + stderr);
                    return stdout;
                }
            }
            finally
            {
                try { File.Delete(sqlPath); } catch { }
                try { File.Delete(scriptPath); } catch { }
            }
        }

        public static int Main(string[] args)
        {
            Console.WriteLine("=== 大岩AI (DataPrism) Pure C# SqlCheckpointEngine Self-Tests ===");

            // Group 1: Tokenize Chinese strings, comments, identifiers, and multi-line offsets
            {
                string sql = "-- 中文注释\r\nSELECT \"销售金额\" AS total_amt,\r\n       '已回款' AS 状态\r\nFROM orders /* block comment */";
                List<int> lineStarts;
                List<SqlToken> tokens = SqlCheckpointEngine.Tokenize(sql, out lineStarts);
                bool hasComment = false, hasQuotedIdent = false, hasChineseStr = false, hasMultiLineLine3 = false;
                for (int i = 0; i < tokens.Count; i++)
                {
                    if (tokens[i].Kind == SqlTokenKind.Comment && tokens[i].Text.Contains("中文注释")) hasComment = true;
                    if (tokens[i].Kind == SqlTokenKind.QuotedIdent && tokens[i].Text.Contains("销售金额")) hasQuotedIdent = true;
                    if (tokens[i].Kind == SqlTokenKind.StringLit && tokens[i].Text.Contains("已回款")) hasChineseStr = true;
                    if (tokens[i].Line == 3 && tokens[i].Text.Contains("已回款")) hasMultiLineLine3 = true;
                }
                AssertTrue("T01_Tokenize_ChineseAndOffsets",
                    lineStarts.Count == 4 && hasComment && hasQuotedIdent && hasChineseStr && hasMultiLineLine3,
                    string.Format("lines={0} comment={1} quoted={2} str={3} line3={4}", lineStarts.Count, hasComment, hasQuotedIdent, hasChineseStr, hasMultiLineLine3));

                SqlAnalysisPlan p = SqlCheckpointEngine.Parse(sql);
                int offFrom = sql.IndexOf("FROM orders", StringComparison.Ordinal);
                int ln, col;
                p.GetLineColFromOffset(offFrom, out ln, out col);
                AssertEqual("T01_GetLineColFromOffset", ln + ":" + col, "4:1", sql);
            }

            // Group 2 & 3 & 4: Multi-level WITH CTE, BETWEEN ... AND ... integrity, SELECT column focus & truncation
            {
                string multiCteSql =
                    "WITH valid_orders AS (\n" +
                    "    SELECT o.order_id, o.customer_id, o.order_date, o.order_status, o.amount_cents\n" +
                    "    FROM orders o\n" +
                    "    WHERE o.order_date BETWEEN '2026-01-01' AND '2026-12-31'\n" +
                    "      AND o.order_status = 'COMPLETED'\n" +
                    "      AND o.amount_cents >= 10000\n" +
                    "),\n" +
                    "cust_agg AS (\n" +
                    "    SELECT c.region,\n" +
                    "           COUNT(*) AS order_cnt,\n" +
                    "           SUM(v.amount_cents) AS sum_amount\n" +
                    "    FROM valid_orders v\n" +
                    "    INNER JOIN customers c ON v.customer_id = c.customer_id\n" +
                    "    GROUP BY c.region\n" +
                    ")\n" +
                    "SELECT a.region,\n" +
                    "       a.order_cnt,\n" +
                    "       a.sum_amount,\n" +
                    "       ROUND(a.sum_amount / 100.0, 2) AS sum_yuan,\n" +
                    "       'FINAL_TAG' AS tag_col\n" +
                    "FROM cust_agg a\n" +
                    "WHERE a.sum_amount > 0\n" +
                    "ORDER BY a.sum_amount DESC;";

                SqlAnalysisPlan plan = SqlCheckpointEngine.Parse(multiCteSql);
                AssertTrue("T02_Parse_CheckpointsCount", plan.AllCheckpoints.Count >= 10, "count=" + plan.AllCheckpoints.Count);

                // BETWEEN ... AND ... must NOT split AND into a broken predicate cutoff before '2026-12-31'
                int posBetweenAnd = multiCteSql.IndexOf("AND '2026-12-31'", StringComparison.Ordinal) + 1;
                SqlCheckpoint cpBetween = plan.FindCheckpointAtOffset(posBetweenAnd);
                AssertTrue("T03_BetweenAndIntact",
                    cpBetween != null && cpBetween.CutoffSql.Contains("BETWEEN '2026-01-01' AND '2026-12-31'"),
                    "label=" + (cpBetween != null ? cpBetween.Label : "null") + " | sql=" + (cpBetween != null ? cpBetween.CutoffSql : ""));

                // Third independent AND must stay inside first CTE and include WITH wrapper
                int posThirdAnd = multiCteSql.IndexOf("AND o.amount_cents >= 10000", StringComparison.Ordinal) + 5;
                SqlCheckpoint cpThirdAnd = plan.FindCheckpointAtOffset(posThirdAnd);
                AssertTrue("T03_IndependentAndPredicate",
                    cpThirdAnd != null && cpThirdAnd.CutoffSql.Contains("o.order_status = 'COMPLETED'") && cpThirdAnd.CutoffSql.Contains("o.amount_cents >= 10000"),
                    "cp=" + (cpThirdAnd != null ? cpThirdAnd.Label : "null"));

                // Second CTE GROUP BY must preserve prerequisite first CTE (valid_orders) in CutoffSql
                int posCustGrp = multiCteSql.IndexOf("GROUP BY c.region", StringComparison.Ordinal) + 2;
                SqlCheckpoint cpGrp = plan.FindCheckpointAtOffset(posCustGrp);
                AssertTrue("T02_SecondCtePreservesFirstCte",
                    cpGrp != null && cpGrp.CutoffSql.Contains("WITH valid_orders AS") && cpGrp.CutoffSql.Contains("GROUP BY c.region"),
                    "cutoff=" + (cpGrp != null ? cpGrp.CutoffSql : "null"));

                // Selecting AS sum_yuan should focus sum_yuan and truncate trailing tag_col
                int posSumYuan = multiCteSql.IndexOf("AS sum_yuan", StringComparison.Ordinal) + 3;
                SqlCheckpoint cpCalcCol = plan.FindCheckpointAtOffset(posSumYuan);
                AssertEqual("T04_FocusColumnName", cpCalcCol != null ? cpCalcCol.FocusColumnName : "", "sum_yuan", multiCteSql);
                AssertTrue("T04_CutoffTruncatesTrailingSelectCols",
                    cpCalcCol != null && cpCalcCol.CutoffSql.Contains("sum_yuan") && !cpCalcCol.CutoffSql.Contains("tag_col"),
                    "cutoff=" + (cpCalcCol != null ? cpCalcCol.CutoffSql : "null"));

                // ORDER BY recovers full outer projection including tag_col
                int posOrderBy = multiCteSql.IndexOf("ORDER BY a.sum_amount", StringComparison.Ordinal) + 2;
                SqlCheckpoint cpOrder = plan.FindCheckpointAtOffset(posOrderBy);
                AssertTrue("T04_OrderByRestoresFullProjection",
                    cpOrder != null && cpOrder.CutoffSql.Contains("tag_col") && cpOrder.CutoffSql.Contains("WITH valid_orders AS"),
                    "cutoff=" + (cpOrder != null ? cpOrder.CutoffSql : "null"));

                // Group 6: Execute parsed CutoffSql end-to-end against bundled samples/analysis_demo.sqlite
                string sampleSqlite = ResolveSampleSqlite();
                AssertTrue("T06_SampleSqliteExists", !string.IsNullOrEmpty(sampleSqlite) && File.Exists(sampleSqlite), "path=" + sampleSqlite);
                string py = FindPythonWithSqlite();
                if (!string.IsNullOrEmpty(sampleSqlite) && !string.IsNullOrEmpty(py))
                {
                    string resBetween = RunSqliteQueryJsonRows(py, sampleSqlite, cpBetween.CutoffSql);
                    string resThird = RunSqliteQueryJsonRows(py, sampleSqlite, cpThirdAnd.CutoffSql);
                    string resCalc = RunSqliteQueryJsonRows(py, sampleSqlite, cpCalcCol.CutoffSql);
                    string resFinal = RunSqliteQueryJsonRows(py, sampleSqlite, cpOrder.CutoffSql);

                    AssertTrue("T06_SqliteBetweenExec", resBetween.Contains("ROWS=20"), resBetween.Replace("\n", " "));
                    AssertTrue("T06_SqliteCalcColExec",
                        resCalc.Contains("COLS=region,order_cnt,sum_amount,sum_yuan")
                        && !resCalc.Contains("tag_col")
                        && resCalc.Contains("ROWS=4")
                        && resCalc.Contains("华北|2|70000|700.0")
                        && resCalc.Contains("西南|1|10000|100.0"),
                        resCalc.Replace("\n", " "));
                    AssertTrue("T06_SqliteFinalFullColsExec",
                        resFinal.Contains("COLS=region,order_cnt,sum_amount,sum_yuan,tag_col")
                        && resFinal.Contains("ROWS=4")
                        && resFinal.Contains("FINAL_TAG"),
                        resFinal.Replace("\n", " "));
                    AssertTrue("T06_SqliteStepRowMonotonic",
                        resThird.Contains("ROWS=7"),
                        resThird.Replace("\n", " "));
                }
            }

            // Group 5: IsSafeReadOnlyQuery & ApplyPreviewLimit
            {
                string reason;
                AssertTrue("T05_AllowSimpleSelect", SqlCheckpointEngine.IsSafeReadOnlyQuery("SELECT 1;", out reason), "reason=" + reason);
                AssertTrue("T05_AllowWithCte", SqlCheckpointEngine.IsSafeReadOnlyQuery("WITH x AS (SELECT 1 AS a) SELECT * FROM x", out reason), "reason=" + reason);

                AssertTrue("T05_BlockDrop", !SqlCheckpointEngine.IsSafeReadOnlyQuery("DROP TABLE orders;", out reason) && reason.Contains("只读"), "reason=" + reason);
                AssertTrue("T05_BlockDelete", !SqlCheckpointEngine.IsSafeReadOnlyQuery("DELETE FROM orders WHERE 1=1;", out reason) && reason.Contains("只读"), "reason=" + reason);
                AssertTrue("T05_BlockUpdate", !SqlCheckpointEngine.IsSafeReadOnlyQuery("UPDATE orders SET amount_cents=0;", out reason) && reason.Contains("只读"), "reason=" + reason);
                AssertTrue("T05_BlockWriteInsideWith", !SqlCheckpointEngine.IsSafeReadOnlyQuery("WITH x AS (SELECT 1) DELETE FROM orders;", out reason) && reason.Contains("已拦截"), "reason=" + reason);
                AssertTrue("T05_BlockMultiStatement", !SqlCheckpointEngine.IsSafeReadOnlyQuery("SELECT 1; SELECT 2;", out reason) && reason.Contains("多语句"), "reason=" + reason);
                AssertTrue("T05_BlockIntoOutfile", !SqlCheckpointEngine.IsSafeReadOnlyQuery("SELECT * FROM orders INTO OUTFILE 'x.txt';", out reason) && reason.Contains("OUTFILE"), "reason=" + reason);
                AssertTrue("T05_BlockForUpdate", !SqlCheckpointEngine.IsSafeReadOnlyQuery("SELECT * FROM orders FOR UPDATE;", out reason) && reason.Contains("FOR UPDATE"), "reason=" + reason);

                bool trunc1;
                string lim1 = SqlCheckpointEngine.ApplyPreviewLimit("SELECT * FROM orders LIMIT 500;", 200, out trunc1);
                AssertTrue("T05_ApplyPreviewLimitClampsLarge", trunc1 && lim1.EndsWith("LIMIT 200"), lim1);

                bool trunc2;
                string lim2 = SqlCheckpointEngine.ApplyPreviewLimit("SELECT * FROM orders LIMIT 15;", 200, out trunc2);
                AssertTrue("T05_ApplyPreviewLimitKeepsSmaller", !trunc2 && lim2.EndsWith("LIMIT 15"), lim2);

                bool trunc3;
                string lim3 = SqlCheckpointEngine.ApplyPreviewLimit("SELECT * FROM orders;", 200, out trunc3);
                AssertTrue("T05_ApplyPreviewLimitAppendsWhenMissing", trunc3 && lim3.Contains("LIMIT 200"), lim3);
            }

            Console.WriteLine("\n=== KERNEL TEST SUMMARY: PASS={0} | FAIL={1} | TOTAL={2} ===", _passed, _failed, _passed + _failed);
            return (_failed > 0 || _passed == 0) ? 1 : 0;
        }
    }
}
