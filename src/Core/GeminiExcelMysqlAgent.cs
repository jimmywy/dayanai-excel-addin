using System;
using System.Collections;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Net;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Web.Script.Serialization;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;

namespace DataPrism.ExcelAddin
{
    public class MysqlTableResult
    {
        public bool Ok;
        public string ErrorMessage;
        public List<string> Columns = new List<string>();
        public List<string[]> Rows = new List<string[]>();
        public int AffectedRows;
    }

    public static class GeminiExcelMysqlAgent
    {
        private static Form _activeAgentWindow;
        private static TabControl _activeAgentTabs;
        private static SqlStepDebuggerControl _activeSqlDebugger;
        private static string _lastCapturedSql = "";
        private static string _lastCapturedSqlDb = "";
        private static readonly List<string> _sessionHistory = new List<string>();

        public static string GetLastCapturedSql() { return _lastCapturedSql; }
        public static string GetLastCapturedSqlDb() { return _lastCapturedSqlDb; }

        public static void RecordCapturedSql(string sql, string db)
        {
            string s = (sql ?? "").Trim();
            if (s.Length == 0) return;
            _lastCapturedSql = s;
            if (!string.IsNullOrEmpty(db)) _lastCapturedSqlDb = db.Trim();
        }

        private static readonly string[] GeminiFallbackModels = new string[]
        {
            "gemini-3.6-flash",
            "gemini-3.5-flash",
            "gemini-3.1-flash-lite-preview",
            "gemini-3-flash-preview",
            "gemini-3.1-pro-preview"
        };

        #region 1. Gemini & Multi-Provider HTTP Client (Supports AQ.* Auth Keys, Proxies, Failover)

        public static WebProxy ResolveProxy(AiLlmConfig cfg)
        {
            if (cfg == null || cfg.ProxyMode == "SYSTEM") return null; // null means leave HttpWebRequest default system proxy
            if (cfg.ProxyMode == "CUSTOM" && !string.IsNullOrEmpty(cfg.CustomProxyUrl))
            {
                string purl = cfg.CustomProxyUrl.Trim();
                if (!purl.StartsWith("http://", StringComparison.OrdinalIgnoreCase) &&
                    !purl.StartsWith("https://", StringComparison.OrdinalIgnoreCase))
                {
                    purl = "http://" + purl;
                }
                return new WebProxy(purl, true);
            }
            return null;
        }

        private static void ApplyProxyConfig(HttpWebRequest req, AiLlmConfig cfg)
        {
            if (cfg == null) return;
            if (cfg.ProxyMode == "DIRECT")
            {
                req.Proxy = null;
            }
            else if (cfg.ProxyMode == "CUSTOM" && !string.IsNullOrEmpty(cfg.CustomProxyUrl))
            {
                WebProxy wp = ResolveProxy(cfg);
                if (wp != null) req.Proxy = wp;
            }
            // ProxyMode == "SYSTEM" uses WebRequest.DefaultWebProxy automatically
        }

        public static List<string> FetchAvailableModels(AiLlmConfig cfg, out string statusMsg)
        {
            List<string> models = new List<string>();
            statusMsg = "";
            try
            {
                ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12;
                string key = (cfg.ApiKey ?? "").Trim();
                if (string.IsNullOrEmpty(key))
                {
                    statusMsg = "请先填写 API Key。";
                    return models;
                }

                string baseUrl = (cfg.ApiEndpoint ?? "https://generativelanguage.googleapis.com/v1beta").Trim().TrimEnd('/');
                string url = cfg.ProviderType == "OPENAI_COMPAT" ? (baseUrl + "/models") : (baseUrl + "/models");
                if (cfg.AuthSendMode == "QUERY_PARAM" && cfg.ProviderType != "OPENAI_COMPAT")
                {
                    url += (url.IndexOf('?') >= 0 ? "&" : "?") + "key=" + Uri.EscapeDataString(key);
                }

                HttpWebRequest req = (HttpWebRequest)WebRequest.Create(url);
                req.Method = "GET";
                req.Timeout = Math.Max(8, cfg.TimeoutSeconds) * 1000;
                req.ReadWriteTimeout = req.Timeout;
                ApplyProxyConfig(req, cfg);

                if (cfg.ProviderType == "OPENAI_COMPAT" || cfg.AuthSendMode == "BEARER")
                {
                    req.Headers["Authorization"] = "Bearer " + key;
                }
                else if (cfg.AuthSendMode != "QUERY_PARAM")
                {
                    req.Headers["x-goog-api-key"] = key;
                }

                using (HttpWebResponse resp = (HttpWebResponse)req.GetResponse())
                using (StreamReader sr = new StreamReader(resp.GetResponseStream(), Encoding.UTF8))
                {
                    JavaScriptSerializer js = new JavaScriptSerializer();
                    js.MaxJsonLength = 16 * 1024 * 1024;
                    Dictionary<string, object> root = js.Deserialize<Dictionary<string, object>>(sr.ReadToEnd());
                    if (root != null && root.ContainsKey("models"))
                    {
                        ArrayList arr = root["models"] as ArrayList;
                        if (arr != null)
                        {
                            foreach (object item in arr)
                            {
                                Dictionary<string, object> md = item as Dictionary<string, object>;
                                if (md == null) continue;
                                string nm = Convert.ToString(md["name"] ?? "").Replace("models/", "");
                                if (nm.IndexOf("tts", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                    nm.IndexOf("image", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                    nm.IndexOf("lyria", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                    nm.IndexOf("embedding", StringComparison.OrdinalIgnoreCase) >= 0)
                                    continue;
                                if (!string.IsNullOrEmpty(nm)) models.Add(nm);
                            }
                        }
                    }
                    else if (root != null && root.ContainsKey("data"))
                    {
                        ArrayList arr = root["data"] as ArrayList;
                        if (arr != null)
                        {
                            foreach (object item in arr)
                            {
                                Dictionary<string, object> md = item as Dictionary<string, object>;
                                if (md != null && md.ContainsKey("id")) models.Add(Convert.ToString(md["id"]));
                            }
                        }
                    }
                }
                statusMsg = string.Format("成功拉取 {0} 个可用文本/推理模型。", models.Count);
            }
            catch (Exception ex)
            {
                statusMsg = "拉取模型失败：" + ExtractWebError(ex);
            }
            return models;
        }

        public static string TestLlmConnection(AiLlmConfig cfg)
        {
            Stopwatch sw = Stopwatch.StartNew();
            string usedModel;
            string err;
            string reply;
            int origTimeout = cfg != null ? cfg.TimeoutSeconds : 35;
            try
            {
                if (cfg != null) cfg.TimeoutSeconds = Math.Min(Math.Max(8, origTimeout), 10);
                reply = CallLlmText(cfg, "你是一个连接测试助手。", "请仅回复：连接成功_OK", false, out usedModel, out err);
            }
            finally
            {
                if (cfg != null) cfg.TimeoutSeconds = origTimeout;
            }
            sw.Stop();
            if (!string.IsNullOrEmpty(err))
            {
                return string.Format("❌ API 连接失败 ({0}ms)：{1}", sw.ElapsedMilliseconds, err);
            }
            return string.Format("✓ API 握手成功！模型={0} | 耗时={1}ms | 响应={2}", usedModel, sw.ElapsedMilliseconds, reply.Trim());
        }

        public static string CallLlmText(
            AiLlmConfig cfg,
            string systemInstruction,
            string userPrompt,
            bool jsonMode,
            out string actualModelUsed,
            out string errorOut
        )
        {
            actualModelUsed = cfg != null ? cfg.ModelName : "";
            errorOut = "";
            if (cfg == null || string.IsNullOrEmpty((cfg.ApiKey ?? "").Trim()))
            {
                errorOut = "尚未配置有效的 API Key。";
                return "";
            }

            ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12;
            List<string> candidateModels = new List<string>();
            string primary = string.IsNullOrEmpty((cfg.ModelName ?? "").Trim()) ? "gemini-3.6-flash" : cfg.ModelName.Trim().Replace("models/", "");
            candidateModels.Add(primary);

            if (cfg.AutoFailoverModels && cfg.ProviderType != "OPENAI_COMPAT")
            {
                for (int i = 0; i < GeminiFallbackModels.Length; i++)
                {
                    if (!candidateModels.Contains(GeminiFallbackModels[i]))
                        candidateModels.Add(GeminiFallbackModels[i]);
                }
            }

            string lastErr = "";
            for (int i = 0; i < candidateModels.Count; i++)
            {
                string mdl = candidateModels[i];
                string attemptErr;
                string res = CallSingleModelOnce(cfg, mdl, systemInstruction, userPrompt, jsonMode, out attemptErr);
                if (string.IsNullOrEmpty(attemptErr) && !string.IsNullOrEmpty(res))
                {
                    actualModelUsed = mdl;
                    return res;
                }
                lastErr = attemptErr;
                // Only failover on 503/429/404/timeout
                if (!cfg.AutoFailoverModels) break;
                if (attemptErr.IndexOf("401") >= 0 || attemptErr.IndexOf("403") >= 0 || attemptErr.IndexOf("API_KEY_INVALID") >= 0)
                    break;
            }
            errorOut = lastErr;
            return "";
        }

        private static string CallSingleModelOnce(
            AiLlmConfig cfg,
            string modelName,
            string systemInstruction,
            string userPrompt,
            bool jsonMode,
            out string err
        )
        {
            err = "";
            JavaScriptSerializer js = new JavaScriptSerializer();
            js.MaxJsonLength = 32 * 1024 * 1024;
            string key = cfg.ApiKey.Trim();
            string baseUrl = (cfg.ApiEndpoint ?? "").Trim().TrimEnd('/');

            try
            {
                if (cfg.ProviderType == "OPENAI_COMPAT")
                {
                    string url = baseUrl.EndsWith("/chat/completions", StringComparison.OrdinalIgnoreCase)
                        ? baseUrl
                        : (baseUrl + "/chat/completions");
                    Dictionary<string, object> body = new Dictionary<string, object>
                    {
                        { "model", modelName },
                        { "temperature", cfg.Temperature },
                        { "max_tokens", Math.Max(256, cfg.MaxOutputTokens) },
                        { "messages", new object[] {
                            new Dictionary<string, string> { { "role", "system" }, { "content", systemInstruction ?? "" } },
                            new Dictionary<string, string> { { "role", "user" }, { "content", userPrompt ?? "" } }
                        }}
                    };
                    if (jsonMode)
                    {
                        body["response_format"] = new Dictionary<string, string> { { "type", "json_object" } };
                    }
                    HttpWebRequest req = (HttpWebRequest)WebRequest.Create(url);
                    req.Method = "POST";
                    req.ContentType = "application/json; charset=utf-8";
                    req.Headers["Authorization"] = "Bearer " + key;
                    req.Timeout = Math.Max(10, cfg.TimeoutSeconds) * 1000;
                    req.ReadWriteTimeout = req.Timeout;
                    ApplyProxyConfig(req, cfg);

                    byte[] payload = Encoding.UTF8.GetBytes(js.Serialize(body));
                    req.ContentLength = payload.Length;
                    using (Stream st = req.GetRequestStream()) st.Write(payload, 0, payload.Length);
                    using (HttpWebResponse resp = (HttpWebResponse)req.GetResponse())
                    using (StreamReader sr = new StreamReader(resp.GetResponseStream(), Encoding.UTF8))
                    {
                        Dictionary<string, object> root = js.Deserialize<Dictionary<string, object>>(sr.ReadToEnd());
                        ArrayList choices = root["choices"] as ArrayList;
                        if (choices != null && choices.Count > 0)
                        {
                            Dictionary<string, object> msg = ((Dictionary<string, object>)choices[0])["message"] as Dictionary<string, object>;
                            return Convert.ToString(msg["content"] ?? "");
                        }
                    }
                    err = "响应中未包含 choices 内容。";
                    return "";
                }
                else
                {
                    // Google Gemini Native (/v1beta/models/{model}:generateContent) or Vertex AI Express
                    string url;
                    if (cfg.ProviderType == "GEMINI_VERTEX")
                    {
                        string proj = !string.IsNullOrEmpty(cfg.GcpProjectNumber) ? cfg.GcpProjectNumber.Trim() : (cfg.GcpProjectId ?? "").Replace("projects/", "").Trim();
                        string loc = string.IsNullOrEmpty(cfg.GcpLocation) ? "global" : cfg.GcpLocation.Trim();
                        if (string.IsNullOrEmpty(baseUrl) || baseUrl.IndexOf("generativelanguage") >= 0)
                            baseUrl = "https://aiplatform.googleapis.com/v1beta1";
                        url = string.Format("{0}/projects/{1}/locations/{2}/publishers/google/models/{3}:generateContent", baseUrl, proj, loc, modelName);
                    }
                    else
                    {
                        if (string.IsNullOrEmpty(baseUrl)) baseUrl = "https://generativelanguage.googleapis.com/v1beta";
                        url = string.Format("{0}/models/{1}:generateContent", baseUrl, modelName);
                    }

                    if (cfg.AuthSendMode == "QUERY_PARAM")
                    {
                        url += (url.IndexOf('?') >= 0 ? "&" : "?") + "key=" + Uri.EscapeDataString(key);
                    }

                    Dictionary<string, object> genCfg = new Dictionary<string, object>
                    {
                        { "temperature", cfg.Temperature },
                        { "maxOutputTokens", Math.Max(512, cfg.MaxOutputTokens) }
                    };
                    if (jsonMode)
                    {
                        genCfg["responseMimeType"] = "application/json";
                    }

                    Dictionary<string, object> reqObj = new Dictionary<string, object>
                    {
                        { "contents", new object[] {
                            new Dictionary<string, object> {
                                { "role", "user" },
                                { "parts", new object[] { new Dictionary<string, string> { { "text", userPrompt ?? "" } } } }
                            }
                        }},
                        { "generationConfig", genCfg }
                    };
                    if (!string.IsNullOrEmpty(systemInstruction))
                    {
                        reqObj["systemInstruction"] = new Dictionary<string, object>
                        {
                            { "parts", new object[] { new Dictionary<string, string> { { "text", systemInstruction } } } }
                        };
                    }

                    HttpWebRequest req = (HttpWebRequest)WebRequest.Create(url);
                    req.Method = "POST";
                    req.ContentType = "application/json; charset=utf-8";
                    req.Timeout = Math.Max(10, cfg.TimeoutSeconds) * 1000;
                    req.ReadWriteTimeout = req.Timeout;
                    ApplyProxyConfig(req, cfg);

                    if (cfg.AuthSendMode == "BEARER")
                        req.Headers["Authorization"] = "Bearer " + key;
                    else if (cfg.AuthSendMode != "QUERY_PARAM")
                        req.Headers["x-goog-api-key"] = key;

                    byte[] payload = Encoding.UTF8.GetBytes(js.Serialize(reqObj));
                    req.ContentLength = payload.Length;
                    using (Stream st = req.GetRequestStream()) st.Write(payload, 0, payload.Length);
                    using (HttpWebResponse resp = (HttpWebResponse)req.GetResponse())
                    using (StreamReader sr = new StreamReader(resp.GetResponseStream(), Encoding.UTF8))
                    {
                        Dictionary<string, object> root = js.Deserialize<Dictionary<string, object>>(sr.ReadToEnd());
                        ArrayList cands = root != null && root.ContainsKey("candidates") ? root["candidates"] as ArrayList : null;
                        if (cands != null && cands.Count > 0)
                        {
                            Dictionary<string, object> c0 = cands[0] as Dictionary<string, object>;
                            Dictionary<string, object> content = c0 != null && c0.ContainsKey("content") ? c0["content"] as Dictionary<string, object> : null;
                            ArrayList parts = content != null && content.ContainsKey("parts") ? content["parts"] as ArrayList : null;
                            if (parts != null && parts.Count > 0)
                            {
                                StringBuilder sb = new StringBuilder();
                                for (int p = 0; p < parts.Count; p++)
                                {
                                    Dictionary<string, object> pd = parts[p] as Dictionary<string, object>;
                                    if (pd == null) continue;
                                    if (pd.ContainsKey("thought") && Convert.ToBoolean(pd["thought"])) continue;
                                    if (pd.ContainsKey("text")) sb.Append(Convert.ToString(pd["text"]));
                                }
                                return sb.ToString();
                            }
                        }
                    }
                    err = "Gemini 返回结果为空。";
                    return "";
                }
            }
            catch (Exception ex)
            {
                err = ExtractWebError(ex);
                return "";
            }
        }

        private static string ExtractWebError(Exception ex)
        {
            WebException wex = ex as WebException;
            if (wex != null && wex.Response != null)
            {
                try
                {
                    HttpWebResponse hr = wex.Response as HttpWebResponse;
                    string code = hr != null ? ((int)hr.StatusCode).ToString() : "";
                    using (StreamReader sr = new StreamReader(wex.Response.GetResponseStream(), Encoding.UTF8))
                    {
                        string body = sr.ReadToEnd();
                        if (body.Length > 260) body = body.Substring(0, 260) + "...";
                        return "HTTP " + code + " " + body;
                    }
                }
                catch { }
            }
            return ex.Message;
        }

        #endregion

        #region 2. Direct MySQL SQL Execution Bridge (mysql.exe CLI + Gateway Fallback)

        public static string FindMysqlCliPath()
        {
            string[] candidates = new string[]
            {
                @"C:\Program Files\MySQL\MySQL Server 8.4\bin\mysql.exe",
                @"C:\Program Files\MySQL\MySQL Server 8.0\bin\mysql.exe",
                @"C:\Program Files\MySQL\MySQL Server 5.7\bin\mysql.exe",
                @"C:\Program Files (x86)\MySQL\MySQL Server 8.0\bin\mysql.exe",
                @"C:\Program Files (x86)\MySQL\MySQL Server 5.7\bin\mysql.exe",
                @"C:\xampp\mysql\bin\mysql.exe"
            };
            for (int i = 0; i < candidates.Length; i++)
            {
                if (File.Exists(candidates[i])) return candidates[i];
            }
            try
            {
                string pathEnv = Environment.GetEnvironmentVariable("PATH") ?? "";
                string[] pathDirs = pathEnv.Split(new char[] { ';' }, StringSplitOptions.RemoveEmptyEntries);
                for (int i = 0; i < pathDirs.Length; i++)
                {
                    string p = Path.Combine(pathDirs[i].Trim(), "mysql.exe");
                    if (File.Exists(p)) return p;
                }
            }
            catch { }
            try
            {
                if (Directory.Exists(@"C:\Program Files\MySQL"))
                {
                    string[] found = Directory.GetFiles(@"C:\Program Files\MySQL", "mysql.exe", SearchOption.AllDirectories);
                    if (found.Length > 0) return found[0];
                }
            }
            catch { }
            return null;
        }

        public static bool IsReadOnlySql(string sql)
        {
            string raw = sql ?? "";
            if (string.IsNullOrEmpty(raw.Trim())) return false;

            // Remove block comments, line comments (-- / #), and quoted literals so structural inspection cannot be bypassed
            string sanitized = Regex.Replace(raw, @"/\*[\s\S]*?\*/|--[^\r\n]*|#[^\r\n]*|'(?:\\.|[^'\\])*'|""(?:\\.|[^""\\])*""|`[^`]*`", " ");
            string trimmed = sanitized.Trim();
            if (trimmed.EndsWith(";")) trimmed = trimmed.Substring(0, trimmed.Length - 1).TrimEnd();

            // Strictly disallow multi-statement execution (semicolons anywhere inside stripped SQL)
            if (trimmed.IndexOf(';') >= 0) return false;

            if (!Regex.IsMatch(trimmed, @"^(SELECT|SHOW|DESCRIBE|DESC|EXPLAIN|WITH)\b", RegexOptions.IgnoreCase))
                return false;

            if (Regex.IsMatch(trimmed, @"\b(INTO\s+(OUTFILE|DUMPFILE)|LOAD_FILE\s*\(|FOR\s+UPDATE|LOCK\s+IN\s+SHARE\s+MODE|INSERT|UPDATE|DELETE|REPLACE|MERGE|DROP|ALTER|CREATE|TRUNCATE|RENAME|GRANT|REVOKE|CALL|EXECUTE|PREPARE|DEALLOCATE|SET|DO|HANDLER)\b", RegexOptions.IgnoreCase))
                return false;

            return true;
        }

        private static bool IsSafeCliHost(string host)
        {
            return !string.IsNullOrEmpty(host) && Regex.IsMatch(host, @"^[A-Za-z0-9.\-:_\[\]]+$");
        }

        private static bool IsSafeCliUser(string user)
        {
            return !string.IsNullOrEmpty(user) && Regex.IsMatch(user, @"^[A-Za-z0-9._\-@]+$");
        }

        public static MysqlTableResult ExecuteMysqlQuery(AiLlmConfig cfg, string databaseOverride, string sql)
        {
            MysqlTableResult res = new MysqlTableResult();
            if (cfg == null) { res.ErrorMessage = "配置为空"; return res; }
            string db = !string.IsNullOrEmpty(databaseOverride) ? databaseOverride.Trim() : (cfg.MysqlDatabase ?? "").Trim();

            if (!IsReadOnlySql(sql) && !cfg.AllowMysqlWrite)
            {
                res.ErrorMessage = "安全拦截：当前处于【MySQL 只读安全模式】，已阻止非只读或多语句执行。如需允许 AI 建表或写入数据，请在【API连接设置】勾选允许 MySQL 写操作。";
                return res;
            }

            string host = string.IsNullOrEmpty(cfg.MysqlHost) ? "127.0.0.1" : cfg.MysqlHost.Trim();
            int port = (cfg.MysqlPort >= 1 && cfg.MysqlPort <= 65535) ? cfg.MysqlPort : 3306;
            string user = string.IsNullOrEmpty(cfg.MysqlUser) ? "root" : cfg.MysqlUser.Trim();

            if (!IsSafeCliHost(host)) { res.ErrorMessage = "MySQL 主机名包含非法字符。"; return res; }
            if (!IsSafeCliUser(user)) { res.ErrorMessage = "MySQL 用户名包含非法字符。"; return res; }
            if (!string.IsNullOrEmpty(db) && !Regex.IsMatch(db, @"^[A-Za-z0-9_$\-]+$"))
            {
                res.ErrorMessage = "MySQL 数据库名包含非法字符。";
                return res;
            }

            string cli = FindMysqlCliPath();
            if (!string.IsNullOrEmpty(cli))
            {
                try
                {
                    ProcessStartInfo psi = new ProcessStartInfo();
                    psi.FileName = cli;
                    StringBuilder args = new StringBuilder();
                    args.AppendFormat("-h \"{0}\" -P {1} -u \"{2}\" --default-character-set=utf8mb4 --batch --raw ",
                        host, port, user);
                    if (!string.IsNullOrEmpty(db))
                    {
                        args.AppendFormat("-D \"{0}\" ", db);
                    }

                    psi.Arguments = args.ToString();
                    psi.UseShellExecute = false;
                    psi.CreateNoWindow = true;
                    psi.RedirectStandardInput = true;
                    psi.RedirectStandardOutput = true;
                    psi.RedirectStandardError = true;
                    psi.StandardOutputEncoding = Encoding.UTF8;
                    psi.StandardErrorEncoding = Encoding.UTF8;
                    if (!string.IsNullOrEmpty(cfg.MysqlPassword))
                    {
                        psi.EnvironmentVariables["MYSQL_PWD"] = cfg.MysqlPassword;
                    }

                    using (Process p = Process.Start(psi))
                    {
                        // Pass SQL via UTF-8 StandardInput instead of fragile CLI `-e` shell quoting
                        using (StreamWriter swIn = new StreamWriter(p.StandardInput.BaseStream, new UTF8Encoding(false)))
                        {
                            swIn.WriteLine(sql ?? "");
                        }

                        // Drain stderr on a worker thread simultaneously to avoid pipe buffer deadlocks
                        StringBuilder errSb = new StringBuilder();
                        System.Threading.Thread errReader = new System.Threading.Thread(delegate()
                        {
                            try { errSb.Append(p.StandardError.ReadToEnd()); } catch { }
                        });
                        errReader.IsBackground = true;
                        errReader.Start();

                        string stdout = p.StandardOutput.ReadToEnd();
                        bool exited = p.WaitForExit(15000);
                        errReader.Join(1500);

                        if (!exited)
                        {
                            try { p.Kill(); } catch { }
                            res.ErrorMessage = "MySQL 查询执行超时（>15 秒），已安全终止进程。";
                            return res;
                        }

                        string stderr = errSb.ToString();
                        if (p.ExitCode != 0)
                        {
                            res.ErrorMessage = string.IsNullOrEmpty(stderr) ? ("MySQL 退出码 " + p.ExitCode) : stderr.Trim();
                            return res;
                        }

                        string[] lines = stdout.Split(new string[] { "\r\n", "\n" }, StringSplitOptions.None);
                        int nonEmptyIdx = 0;
                        for (int i = 0; i < lines.Length; i++)
                        {
                            if (i == lines.Length - 1 && lines[i].Length == 0) continue;
                            string[] cols = lines[i].Split('\t');
                            if (nonEmptyIdx == 0)
                            {
                                for (int c = 0; c < cols.Length; c++) res.Columns.Add(cols[c]);
                            }
                            else
                            {
                                res.Rows.Add(cols);
                            }
                            nonEmptyIdx++;
                        }
                        res.Ok = true;
                        return res;
                    }
                }
                catch (Exception ex)
                {
                    res.ErrorMessage = ex.Message;
                    return res;
                }
            }

            res.ErrorMessage = "未找到本机 mysql.exe 客户端，无法直接执行自定义 SQL（拒绝以全表拉取替代过滤查询）。";
            return res;
        }

        public static string TestMysqlConnection(AiLlmConfig cfg)
        {
            MysqlTableResult ver = ExecuteMysqlQuery(cfg, "", "SELECT VERSION() AS ver;");
            if (!ver.Ok)
            {
                return "❌ MySQL 连接失败：" + ver.ErrorMessage;
            }
            string vStr = ver.Rows.Count > 0 && ver.Rows[0].Length > 0 ? ver.Rows[0][0] : "OK";
            MysqlTableResult tbls = ExecuteMysqlQuery(cfg, "",
                "SELECT CONCAT(TABLE_SCHEMA,'.',TABLE_NAME,'(',TABLE_TYPE,')') FROM INFORMATION_SCHEMA.TABLES WHERE TABLE_SCHEMA NOT IN ('information_schema','mysql','performance_schema','sys') LIMIT 10;");
            List<string> names = new List<string>();
            if (tbls.Ok)
            {
                for (int i = 0; i < tbls.Rows.Count; i++)
                {
                    if (tbls.Rows[i].Length > 0) names.Add(tbls.Rows[i][0]);
                }
            }
            return string.Format("✓ MySQL 连通成功！Server={0} | 发现业务对象：{1}",
                vStr, names.Count > 0 ? string.Join(", ", names.ToArray()) : "(暂无用户表)");
        }

        public static string BuildLiveMysqlSchemaContext(AiLlmConfig cfg)
        {
            try
            {
                MysqlTableResult cols = ExecuteMysqlQuery(cfg, "",
                    "SELECT TABLE_SCHEMA, TABLE_NAME, COLUMN_NAME, DATA_TYPE FROM INFORMATION_SCHEMA.COLUMNS " +
                    "WHERE TABLE_SCHEMA NOT IN ('information_schema','mysql','performance_schema','sys') " +
                    "ORDER BY TABLE_SCHEMA, TABLE_NAME, ORDINAL_POSITION LIMIT 120;");
                if (!cols.Ok || cols.Rows.Count == 0)
                    return "MySQL 状态：" + (cols.ErrorMessage ?? "未连接或无业务表");

                Dictionary<string, List<string>> byTable = new Dictionary<string, List<string>>(StringComparer.OrdinalIgnoreCase);
                for (int i = 0; i < cols.Rows.Count; i++)
                {
                    string[] r = cols.Rows[i];
                    if (r.Length < 4) continue;
                    string tk = r[0] + "." + r[1];
                    List<string> list;
                    if (!byTable.TryGetValue(tk, out list))
                    {
                        list = new List<string>();
                        byTable[tk] = list;
                    }
                    list.Add(r[2] + "(" + r[3] + ")");
                }
                StringBuilder sb = new StringBuilder();
                sb.AppendLine("已连接 MySQL (" + cfg.MysqlHost + ":" + cfg.MysqlPort + ", 默认库=" + cfg.MysqlDatabase + ", 允许写入=" + cfg.AllowMysqlWrite + ") 库表结构：");
                foreach (KeyValuePair<string, List<string>> kv in byTable)
                {
                    sb.AppendLine("  - " + kv.Key + ": " + string.Join(", ", kv.Value.ToArray()));
                }
                return sb.ToString();
            }
            catch
            {
                return "MySQL 未就绪。";
            }
        }

        [DllImport("user32.dll")]
        private static extern bool PostMessage(IntPtr hWnd, uint Msg, IntPtr wParam, IntPtr lParam);
        private const uint WM_KEYDOWN = 0x0100;
        private const int VK_ESCAPE = 0x1B;

        private static void EnsureExcelReadyForMutation(Excel.Application app)
        {
            if (app == null) return;
            try
            {
                if (!app.Ready)
                {
                    IntPtr hwnd = new IntPtr(app.Hwnd);
                    if (hwnd != IntPtr.Zero)
                    {
                        PostMessage(hwnd, WM_KEYDOWN, new IntPtr(VK_ESCAPE), IntPtr.Zero);
                        Application.DoEvents();
                        System.Threading.Thread.Sleep(60);
                    }
                }
            }
            catch
            {
                try
                {
                    IntPtr hwnd = new IntPtr(app.Hwnd);
                    if (hwnd != IntPtr.Zero)
                    {
                        PostMessage(hwnd, WM_KEYDOWN, new IntPtr(VK_ESCAPE), IntPtr.Zero);
                        Application.DoEvents();
                        System.Threading.Thread.Sleep(60);
                    }
                }
                catch { }
            }
            try
            {
                Excel.Worksheet ws = app.ActiveSheet as Excel.Worksheet;
                if (ws != null && ws.ProtectContents)
                {
                    try { ws.Unprotect(Type.Missing); } catch { }
                }
            }
            catch { }
        }

        public static string BuildLiveExcelContext(Excel.Application app, Dictionary<string, SheetReportBinding> bindings)
        {
            if (app == null || app.Workbooks.Count == 0 || app.ActiveWorkbook == null)
                return "当前无打开的 Excel 工作簿。";

            StringBuilder sb = new StringBuilder();
            Excel.Workbook wb = app.ActiveWorkbook;
            Excel.Worksheet activeWs = app.ActiveSheet as Excel.Worksheet;
            string selAddr = "";
            try
            {
                Excel.Range sel = app.Selection as Excel.Range;
                if (sel != null) selAddr = sel.Address[false, false, Excel.XlReferenceStyle.xlA1, Type.Missing, Type.Missing];
            }
            catch { }

            sb.AppendLine("当前活动工作表: [" + (activeWs != null ? activeWs.Name : "") + "]" +
                (!string.IsNullOrEmpty(selAddr) ? (" (当前选中区域: " + selAddr + ")") : "") + "，工作簿内全部 Sheet 概览：");

            foreach (Excel.Worksheet ws in wb.Worksheets)
            {
                Excel.Range used = ws.UsedRange;
                int rawRows = used != null ? used.Rows.Count : 0;
                int rawCols = used != null ? used.Columns.Count : 0;
                SheetSchemaInfo sc = AiOfficeAndCrossSheetEngine.InspectSheetSchema(ws);
                bool bound = bindings != null && bindings.ContainsKey(ws.Name);
                if (sc == null || sc.Columns.Count == 0)
                {
                    sb.AppendLine("  - Sheet '" + ws.Name + "': (空白表或待写入)");
                    continue;
                }
                List<string> cList = new List<string>();
                for (int i = 0; i < sc.Columns.Count; i++)
                {
                    cList.Add(sc.Columns[i].ColLetter + "=" + sc.Columns[i].HeaderName + (sc.Columns[i].IsMostlyNumeric ? "[数值]" : "[文本]"));
                }
                string lastColLet = ExcelSheetRenderer.ColIndexToLetters(Math.Max(1, rawCols));
                sb.AppendFormat("  - Sheet '{0}' (已用区域 A1:{1}{2}, 表头第{3}行, 数据行{4}..{5}{6}): {7}\r\n",
                    ws.Name, lastColLet, rawRows, sc.HeaderRow, sc.DataStartRow, sc.DataEndRow,
                    bound ? ", 已绑定数棱多维透视" : "",
                    string.Join(", ", cList.ToArray()));

                if (activeWs != null && ws.Name == activeWs.Name)
                {
                    int previewEnd = Math.Min(rawRows, Math.Max(sc.HeaderRow + 15, 16));
                    for (int r = 1; r <= previewEnd; r++)
                    {
                        List<string> vals = new List<string>();
                        for (int c = 1; c <= Math.Min(rawCols, 14); c++)
                        {
                            object v = ((Excel.Range)ws.Cells[r, c]).Value2;
                            string sv = v != null ? Convert.ToString(v) : "";
                            if (sv.Length > 28) sv = sv.Substring(0, 28) + "..";
                            vals.Add(ExcelSheetRenderer.ColIndexToLetters(c) + r + ":" + sv);
                        }
                        sb.AppendLine("      第" + r + "行: " + string.Join(" | ", vals.ToArray()));
                    }
                    if (rawRows > previewEnd)
                    {
                        sb.AppendLine(string.Format("      ...(共 {0} 行，如需读取更多行可调用 excel_read_range)...", rawRows));
                    }
                }
            }
            return sb.ToString();
        }

        #endregion

        #region 3. Autonomous Full-Featured Excel + MySQL AI Agent Executor

        public static string RunAgentTurn(CoreEngineController controller, Excel.Application app, Dictionary<string, SheetReportBinding> bindings, string userInstruction)
        {
            AiLlmConfig cfg = AiOfficeAndCrossSheetEngine.LoadLlmConfig();
            if (!cfg.Enabled || string.IsNullOrEmpty((cfg.ApiKey ?? "").Trim()))
            {
                return AiOfficeAndCrossSheetEngine.RouteCopilotPrompt(app, bindings, userInstruction);
            }

            EnsureExcelReadyForMutation(app);
            if (app.Workbooks.Count == 0) app.Workbooks.Add(Type.Missing);

            string sysPrompt =
                "你是『数棱智析 DataPrism』内置的全能型企业级 Excel 与 MySQL 数据智能体 (AI Agent)。\n" +
                "你拥有对当前 Excel 工作簿的【完整原生读写与样式操控权限】（包括任意行/列/单元格字体颜色、背景填充色、加粗斜体下划线、字号对齐、边框合并、数字格式、读写任意单元格值与公式、插入删除行列、排序筛选、按条件高亮整行、新建/重命名/复制/删除工作表、冻结窗格、添加批注、插入各类原生图表、跨Sheet匹配/合并/对账、多维透视分析）以及对 MySQL 数据库的实时查询与同步权限。\n" +
                "【核心铁律】：凡是用户要求修改 Excel 格式、颜色、数值、行列、公式、排序、筛选、图表或工作表，你【必须】在 tool_calls 中调用对应的 Excel 工具直接完成修改，严禁推脱说『暂不支持该工具』或让用户手动去点菜单！如果用户提到『sheet』『当前表』『本表』，即指代当前活动工作表（sheet_name 留空或填当前活动工作表名均可；注意 Excel 第 2 行指行号 2 即 row=2，无论第 1 行是不是表头！）。\n\n" +
                "请严格只输出一个合法的 JSON 对象（不要使用 markdown 代码块包裹），结构如下：\n" +
                "{\n" +
                "  \"thought\": \"简要分析用户意图及将调用的具体工具\",\n" +
                "  \"tool_calls\": [\n" +
                "    {\n" +
                "      \"tool\": \"工具名称\",\n" +
                "      \"sheet_name\": \"目标工作表名(可选，留空默认当前活动Sheet)\",\n" +
                "      \"range\": \"A1区域如 A2:L2 或 B5 或 A2:L2,A6:L6 (可选)\",\n" +
                "      \"row\": \"行号如 2 或 6 或 2,6 或 2-5 (可选)\",\n" +
                "      \"start_row\": 0,\n" +
                "      \"end_row\": 0,\n" +
                "      \"column\": \"列字母如 C 或列标题名如 销售额 (可选)\",\n" +
                "      \"font_color\": \"字体颜色如 red / green / blue / #DC2626 / 红色 / 绿色 (可选)\",\n" +
                "      \"bg_color\": \"背景填充色如 #FEF3C7 / lightyellow / 浅黄 / none清除填充 (可选)\",\n" +
                "      \"bold\": null,\n" +
                "      \"italic\": null,\n" +
                "      \"underline\": null,\n" +
                "      \"font_size\": 0,\n" +
                "      \"font_name\": \"字体名(可选)\",\n" +
                "      \"number_format\": \"如 #,##0.00 或 0.00% 或 yyyy-mm-dd 或 @(可选)\",\n" +
                "      \"align\": \"left | center | right (可选)\",\n" +
                "      \"wrap_text\": null,\n" +
                "      \"borders\": \"all | box | thick_bottom | none (可选)\",\n" +
                "      \"merge\": null,\n" +
                "      \"row_height\": 0,\n" +
                "      \"col_width\": 0,\n" +
                "      \"autofit\": false,\n" +
                "      \"value\": \"写入的文本、数字或以=开头的公式(可选)\",\n" +
                "      \"values_2d\": null,\n" +
                "      \"find_text\": \"查找文本(可选)\",\n" +
                "      \"replace_text\": \"替换文本(可选)\",\n" +
                "      \"action\": \"子动作名(可选)\",\n" +
                "      \"count\": 1,\n" +
                "      \"order\": \"asc | desc (可选)\",\n" +
                "      \"operator\": \"> | >= | < | <= | = | != | contains | top_n | bottom_n | duplicate (可选)\",\n" +
                "      \"criteria\": \"筛选或条件阈值(可选)\",\n" +
                "      \"entire_row\": true,\n" +
                "      \"new_name\": \"新工作表名(可选)\",\n" +
                "      \"chart_type\": \"column | bar | line | pie | area | doughnut (可选)\",\n" +
                "      \"title\": \"图表标题或批注内容(可选)\",\n" +
                "      \"category_col\": \"分类轴列(可选)\",\n" +
                "      \"value_cols\": \"数值列逗号分隔(可选)\",\n" +
                "      \"header_name\": \"新增公式列标题(可选)\",\n" +
                "      \"formula\": \"以=开头的Excel公式，禁止XLOOKUP请用INDEX/MATCH(可选)\",\n" +
                "      \"target_col\": \"目标列字母(可选)\",\n" +
                "      \"cell\": \"单元格地址如 J12(可选)\",\n" +
                "      \"database\": \"MySQL库名如 sap_ao_db(可选)\",\n" +
                "      \"sql\": \"MySQL SQL语句(可选)\",\n" +
                "      \"table_name\": \"MySQL表名(可选)\",\n" +
                "      \"as_olap_pivot\": false,\n" +
                "      \"create_chart\": false,\n" +
                "      \"target_sheet\": \"跨表主表(可选)\",\n" +
                "      \"target_key\": \"主表关联列(可选)\",\n" +
                "      \"source_sheet\": \"维表(可选)\",\n" +
                "      \"source_key\": \"维表关联列(可选)\",\n" +
                "      \"return_cols\": \"拉取列逗号分隔(可选)\",\n" +
                "      \"sheets_csv\": \"待合并Sheet逗号分隔(可选)\",\n" +
                "      \"mode\": \"模式参数(可选)\"\n" +
                "    }\n" +
                "  ],\n" +
                "  \"reply\": \"用简洁专业的中文汇报已完成的操作结果与数据结论\"\n" +
                "}\n\n" +
                "【全量可用 tool 清单】：\n" +
                "1. \"excel_format_range\": 修改任意行/列/区域的样式格式！支持 row（如 \"2\"、\"6\"、\"2,6\"、\"2-5\"）、column（列字母或列名）、range（如 \"A2:L2\"），可同时设置 font_color、bg_color、bold、italic、underline、font_size、font_name、number_format、align、wrap_text、borders、merge、row_height、col_width、autofit。例如『第二行变红字、第六行变绿字』可生成两个 excel_format_range 调用：{row:\"2\", font_color:\"red\"} 与 {row:\"6\", font_color:\"green\"}。\n" +
                "2. \"excel_set_values\": 写入或修改单元格/整行/区域的值或公式（支持 range/cell 或 row+column，传 value 或二维数组 values_2d=[[\"合计\",\"\",100]]，或传 find_text + replace_text 批量查找替换；支持顺带传 font_color/bg_color/bold 设置样式）。\n" +
                "3. \"excel_read_range\": 读取指定 sheet_name、range 或 start_row..end_row 的详细单元格内容回传给你继续推理。\n" +
                "4. \"excel_write_formula\": 若传 cell（如 \"J12\"）则在单个单元格写汇总公式（如 =SUM(J2:J11)）；否则在 target_col（或末尾新列）写入标题 header_name 并将首行公式 formula 自动向下填充整列。\n" +
                "5. \"excel_row_col_op\": 行列结构编辑，action 可取 \"insert_row\" | \"delete_row\" | \"insert_col\" | \"delete_col\" | \"clear_contents\" | \"clear_formats\" | \"clear_all\" | \"copy_range\" | \"hide_row\" | \"unhide_row\" | \"hide_col\" | \"unhide_col\" | \"deduplicate\"（配合 row / start_row / end_row / column / count / range / new_name 目标表 / cell 目标位置）。\n" +
                "6. \"excel_sort_filter\": 排序与自动筛选，action=\"sort\"（配合 column 列名或字母, order=\"desc\"|\"asc\"），action=\"filter\"（配合 column, operator, criteria），action=\"clear_filter\" 清除筛选。\n" +
                "7. \"excel_conditional_highlight\": 按数据条件批量高亮整行或单元格！参数 column（列名或列字母）、operator（\">\",\">=\",\"<\",\"<=\",\"=\",\"!=\",\"contains\",\"top_n\",\"bottom_n\",\"duplicate\"）、criteria（阈值或文本）、entire_row（true整行染色/false仅该格）、font_color、bg_color、bold。\n" +
                "8. \"excel_sheet_op\": 工作表与视图管理，action 可取 \"create_sheet\"(sheet_name) | \"rename_sheet\"(sheet_name, new_name) | \"delete_sheet\"(sheet_name) | \"copy_sheet\"(sheet_name, new_name) | \"activate_sheet\"(sheet_name) | \"freeze_panes\"(row/column或默认冻结首行) | \"unfreeze_panes\" | \"add_comment\"(range/cell, title批注内容) | \"insert_chart\"(chart_type, title, category_col, value_cols) | \"create_toc\"(生成全工作簿目录)。\n" +
                "9. \"excel_cross_lookup\": 跨 Sheet 智能匹配（target_sheet, target_key, source_sheet, source_key, return_cols）。\n" +
                "10. \"excel_merge_sheets\": 多 Sheet 列名对齐合并（sheets_csv, sheet_name, as_olap_pivot）。\n" +
                "11. \"excel_reconcile_sheets\": 双 Sheet 差异核对对账（target_sheet 表A, source_sheet 表B, target_key 对账主键列, column 核对金额列）。\n" +
                "12. \"excel_clean_or_outliers\": mode=\"clean\"(去重去空格标准化) | \"outliers\"(四分位异常标红) | \"fix_errors\"(全表公式报错自动包裹IFERROR修复)。\n" +
                "13. \"excel_chart_or_insight\": mode=\"chart\"(一键智能图表) | \"insight\"(生成独立AI经营洞察看板Sheet)。\n" +
                "14. \"excel_olap_action\": 多维透视控制，mode=\"govern_current_sheet\"(将当前普通表转为多维透视表) | \"insert_builtin\" | \"swap_axes\" | \"expand_hierarchy\" | \"collapse_hierarchy\" | \"top5\" | \"bottom5\" | \"zero_suppress\" | \"reset_initial\" | \"undo\" | \"redo\"。\n" +
                "15. \"mysql_query_to_sheet\": 执行 sql 查询 MySQL 写入 Excel 工作表 sheet_name（可选 create_chart=true, as_olap_pivot=true）。\n" +
                "16. \"mysql_inspect\": 执行 sql 探查 MySQL 数据并回传给你继续下一步操作或回答。\n" +
                "17. \"excel_export_to_mysql\": 将 Excel 表 sheet_name 建表同步写入 MySQL database.table_name。";

            List<string> allExecLogs = new List<string>();
            List<string> allThoughts = new List<string>();
            string finalReply = "";
            string lastUsedModel = cfg.ModelName;
            string pendingObservation = "";
            bool compoundUndoOpened = false;

            try
            {
                for (int round = 0; round < 3; round++)
                {
                    string excelCtx = BuildLiveExcelContext(app, bindings);
                    string mysqlCtx = (round == 0) ? BuildLiveMysqlSchemaContext(cfg) : ("默认库: " + cfg.MysqlDatabase);

                    StringBuilder userEnvelope = new StringBuilder();
                    userEnvelope.AppendLine("【当前 Excel 工作簿实时上下文】");
                    userEnvelope.AppendLine(excelCtx);
                    userEnvelope.AppendLine("【当前 MySQL 数据库实时上下文】");
                    userEnvelope.AppendLine(mysqlCtx);
                    if (_sessionHistory.Count > 0 && round == 0)
                    {
                        userEnvelope.AppendLine("【近期对话摘要】");
                        int startH = Math.Max(0, _sessionHistory.Count - 4);
                        for (int i = startH; i < _sessionHistory.Count; i++) userEnvelope.AppendLine(_sessionHistory[i]);
                    }
                    if (!string.IsNullOrEmpty(pendingObservation))
                    {
                        userEnvelope.AppendLine("【上一轮探查工具返回的数据结果（请据此继续执行剩余操作或给出最终结论）】");
                        userEnvelope.AppendLine(pendingObservation);
                    }
                    userEnvelope.AppendLine("【用户当前指令】");
                    userEnvelope.AppendLine(userInstruction);

                    string usedModel;
                    string apiErr;
                    string rawJson = CallLlmText(cfg, sysPrompt, userEnvelope.ToString(), true, out usedModel, out apiErr);
                    if (!string.IsNullOrEmpty(usedModel)) lastUsedModel = usedModel;

                    if (!string.IsNullOrEmpty(apiErr))
                    {
                        if (allExecLogs.Count > 0) break;
                        string fallback = AiOfficeAndCrossSheetEngine.RouteCopilotPrompt(app, bindings, userInstruction);
                        return string.Format("⚠ Gemini API 调用提示 ({0})，已自动切换本地引擎执行：\r\n{1}", apiErr, fallback);
                    }

                    Dictionary<string, object> parsed = TryParseAgentJson(rawJson);
                    if (parsed == null)
                    {
                        if (allExecLogs.Count == 0) return string.Format("🤖 [{0}] {1}", lastUsedModel, rawJson.Trim());
                        finalReply = rawJson.Trim();
                        break;
                    }

                    string thought = parsed.ContainsKey("thought") ? Convert.ToString(parsed["thought"] ?? "") : "";
                    string reply = parsed.ContainsKey("reply") ? Convert.ToString(parsed["reply"] ?? "") : "";
                    if (!string.IsNullOrEmpty(thought)) allThoughts.Add(thought);
                    if (!string.IsNullOrEmpty(reply)) finalReply = reply;

                    ArrayList calls = parsed.ContainsKey("tool_calls") ? parsed["tool_calls"] as ArrayList : null;
                    if (calls == null || calls.Count == 0)
                    {
                        break;
                    }

                    // Open compound undo once before the first mutating Excel tool call in this user prompt
                    if (!compoundUndoOpened && controller != null && HasMutatingExcelCall(calls))
                    {
                        string shortTitle = userInstruction.Length > 24 ? userInstruction.Substring(0, 24) + ".." : userInstruction;
                        controller.BeginCompoundUndo("AI Agent: " + shortTitle, true);
                        compoundUndoOpened = true;
                    }

                    StringBuilder roundInspect = new StringBuilder();
                    bool onlyPureInspectInThisRound = true;
                    bool shouldOpenTaskPane = false;
                    bool abortedOnError = false;
                    EnsureExcelReadyForMutation(app);

                    for (int i = 0; i < calls.Count; i++)
                    {
                        Dictionary<string, object> tc = calls[i] as Dictionary<string, object>;
                        if (tc == null) continue;
                        string tName = GetStr(tc, "tool").ToLowerInvariant();
                        if (tName != "mysql_inspect" && tName != "excel_read_range")
                        {
                            onlyPureInspectInThisRound = false;
                        }
                        if (tName == "mysql_query_to_sheet" || tName == "excel_merge_sheets" ||
                            tName == "excel_cross_lookup" || tName == "excel_olap_action")
                        {
                            shouldOpenTaskPane = true;
                        }
                        else if (tName == "excel_sheet_op")
                        {
                            string act = GetStr(tc, "action").ToLowerInvariant();
                            if (act == "create_sheet" || act == "copy_sheet") shouldOpenTaskPane = true;
                        }

                        string inspectData;
                        string logLine;
                        try
                        {
                            logLine = ExecuteSingleAgentTool(controller, app, bindings, cfg, tc, out inspectData);
                        }
                        catch (Exception tex)
                        {
                            logLine = string.Format("❌ 工具 [{0}] 执行失败（已中止后续步骤）: {1}", tName, tex.Message);
                            inspectData = "";
                            allExecLogs.Add(logLine);
                            abortedOnError = true;
                            break;
                        }
                        allExecLogs.Add(logLine);
                        if (!string.IsNullOrEmpty(inspectData))
                        {
                            roundInspect.AppendLine(inspectData);
                        }
                    }

                    if (abortedOnError) break;

                    if (onlyPureInspectInThisRound && roundInspect.Length > 0 && round < 2)
                    {
                        pendingObservation = roundInspect.ToString();
                        continue; // Let next ReAct round inspect the rows and either run Excel mutations or summarize!
                    }

                    // If mysql_query_to_sheet returned preview rows and reply was generic, enrich reply once
                    if (roundInspect.Length > 0 && string.IsNullOrEmpty(finalReply))
                    {
                        string synthModel, synthErr;
                        string synthReply = CallLlmText(
                            cfg,
                            "你是数棱智析数据分析专家，请根据已执行的操作日志和实测数据，用简洁专业的中文总结执行结果与关键数字。",
                            "用户指令：" + userInstruction + "\n已执行操作：\n" + string.Join("\n", allExecLogs.ToArray()) + "\n数据预览：\n" + roundInspect.ToString(),
                            false,
                            out synthModel,
                            out synthErr
                        );
                        if (string.IsNullOrEmpty(synthErr) && !string.IsNullOrEmpty(synthReply))
                        {
                            finalReply = synthReply.Trim();
                        }
                    }
                    if (controller != null)
                    {
                        if (shouldOpenTaskPane) controller.ShowAndSyncTaskPaneForAnalysis();
                        else controller.NotifyActiveSheetDataChanged();
                    }
                    break;
                }
            }
            finally
            {
                if (compoundUndoOpened && controller != null)
                {
                    controller.EndCompoundUndo();
                }
            }

            StringBuilder finalOut = new StringBuilder();
            finalOut.AppendFormat("✦ 模型：{0}", lastUsedModel);
            if (allThoughts.Count > 0) finalOut.AppendFormat("\r\n🧠 规划：{0}", string.Join(" ➔ ", allThoughts.ToArray()));
            for (int i = 0; i < allExecLogs.Count; i++)
            {
                finalOut.AppendFormat("\r\n🛠 执行[{0}]：{1}", i + 1, allExecLogs[i]);
            }
            if (!string.IsNullOrEmpty(finalReply))
            {
                finalOut.AppendFormat("\r\n💬 结论：{0}", finalReply);
            }

            string histReply = finalReply ?? "";
            _sessionHistory.Add("User: " + userInstruction + " -> Executed: " + allExecLogs.Count + " tools; Reply: " + (histReply.Length > 100 ? histReply.Substring(0, 100) : histReply));
            return finalOut.ToString();
        }

        private static bool HasMutatingExcelCall(ArrayList calls)
        {
            if (calls == null) return false;
            for (int i = 0; i < calls.Count; i++)
            {
                Dictionary<string, object> tc = calls[i] as Dictionary<string, object>;
                if (tc == null) continue;
                string t = GetStr(tc, "tool").ToLowerInvariant();
                string m = GetStr(tc, "mode").ToLowerInvariant();
                if (t == "mysql_inspect" || t == "excel_read_range" || t == "excel_export_to_mysql") continue;
                if (t == "excel_olap_action" && (m == "undo" || m == "redo")) continue;
                return true;
            }
            return false;
        }

        #region Smart Excel Worksheet, Column, Range & Color Resolvers

        private static Excel.Worksheet ResolveWorksheet(Excel.Application app, Excel.Workbook wb, string requestedName, bool createIfMissing)
        {
            if (wb == null && app != null)
            {
                if (app.Workbooks.Count == 0) app.Workbooks.Add(Type.Missing);
                wb = app.ActiveWorkbook;
            }
            if (wb == null) return null;

            string q = (requestedName ?? "").Trim();
            if (string.IsNullOrEmpty(q) ||
                string.Equals(q, "sheet", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(q, "active", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(q, "current", StringComparison.OrdinalIgnoreCase) ||
                q == "当前表" || q == "当前工作表" || q == "活动工作表" || q == "当前sheet" || q == "本表")
            {
                return app.ActiveSheet as Excel.Worksheet ?? (Excel.Worksheet)wb.Worksheets[1];
            }

            // 1. Exact case-insensitive match
            Excel.Worksheet exact = AiOfficeAndCrossSheetEngine.FindSheet(wb, q);
            if (exact != null) return exact;

            if (createIfMissing)
            {
                return AiOfficeAndCrossSheetEngine.FindOrCreateSheet(wb, q);
            }

            // 2. Numeric index hint like "第1个sheet" or "1"
            Match mIdx = Regex.Match(q, @"^(?:第\s*)?(\d+)(?:\s*个?(?:sheet|表|工作表))?$", RegexOptions.IgnoreCase);
            if (mIdx.Success)
            {
                int idx;
                if (int.TryParse(mIdx.Groups[1].Value, out idx) && idx >= 1 && idx <= wb.Worksheets.Count)
                {
                    return (Excel.Worksheet)wb.Worksheets[idx];
                }
            }

            // 3. Partial substring match
            foreach (Excel.Worksheet ws in wb.Worksheets)
            {
                if (ws.Name.IndexOf(q, StringComparison.OrdinalIgnoreCase) >= 0 ||
                    q.IndexOf(ws.Name, StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    return ws;
                }
            }

            // 4. Safe fallback to active worksheet so operations on single-sheet workbooks never fail on alias names
            return app.ActiveSheet as Excel.Worksheet ?? (Excel.Worksheet)wb.Worksheets[1];
        }

        private static void GetEffectiveSheetBounds(Excel.Worksheet ws, out int lastRow, out int lastCol)
        {
            lastRow = 1;
            lastCol = 1;
            if (ws == null) return;
            try
            {
                Excel.Range used = ws.UsedRange;
                if (used != null)
                {
                    lastRow = Math.Max(1, used.Row + used.Rows.Count - 1);
                    lastCol = Math.Max(1, used.Column + used.Columns.Count - 1);
                }
            }
            catch { }
        }

        private static int ParseLettersToColIndex(string letters)
        {
            if (string.IsNullOrEmpty(letters)) return 0;
            string s = letters.Trim().ToUpperInvariant();
            if (!Regex.IsMatch(s, @"^[A-Z]{1,3}$")) return 0;
            int col = 0;
            for (int i = 0; i < s.Length; i++) col = col * 26 + (s[i] - 'A' + 1);
            return col;
        }

        private static int ResolveColumnIndex(Excel.Worksheet ws, SheetSchemaInfo sc, string colSpec)
        {
            if (string.IsNullOrEmpty(colSpec)) return 0;
            string q = colSpec.Trim();

            // Check schema header match FIRST before single-letter check if q has Chinese or >2 chars
            if (sc != null)
            {
                for (int i = 0; i < sc.Columns.Count; i++)
                {
                    if (string.Equals(sc.Columns[i].HeaderName, q, StringComparison.OrdinalIgnoreCase))
                        return sc.Columns[i].ColIndex;
                }
            }

            if (Regex.IsMatch(q, @"^[A-Za-z]{1,3}$"))
            {
                int byLet = ParseLettersToColIndex(q);
                if (byLet >= 1 && byLet <= 16384) return byLet;
            }

            Match mNum = Regex.Match(q, @"^(?:第\s*)?(\d+)(?:\s*列)?$");
            if (mNum.Success)
            {
                int cIdx;
                if (int.TryParse(mNum.Groups[1].Value, out cIdx) && cIdx >= 1 && cIdx <= 16384) return cIdx;
            }

            if (sc != null)
            {
                SheetColumnMeta meta = sc.FindCol(q);
                if (meta != null) return meta.ColIndex;
            }

            // Scan row 1..4 directly in case InspectSheetSchema skipped a column
            int lastR, lastC;
            GetEffectiveSheetBounds(ws, out lastR, out lastC);
            for (int r = 1; r <= Math.Min(lastR, 4); r++)
            {
                for (int c = 1; c <= Math.Min(lastC, 50); c++)
                {
                    string hv = Convert.ToString(((Excel.Range)ws.Cells[r, c]).Value2 ?? "").Trim();
                    if (hv.Length > 0 && (string.Equals(hv, q, StringComparison.OrdinalIgnoreCase) || hv.IndexOf(q, StringComparison.OrdinalIgnoreCase) >= 0))
                        return c;
                }
            }
            return 0;
        }

        private static List<Excel.Range> ResolveTargetRanges(Excel.Worksheet ws, Dictionary<string, object> tc)
        {
            List<Excel.Range> list = new List<Excel.Range>();
            if (ws == null) return list;

            int lastRow, lastCol;
            GetEffectiveSheetBounds(ws, out lastRow, out lastCol);
            int safeMaxCol = Math.Max(1, Math.Min(lastCol, 200));
            int safeMaxRow = Math.Max(1, Math.Min(lastRow, 50000));
            string maxColLet = ExcelSheetRenderer.ColIndexToLetters(safeMaxCol);
            SheetSchemaInfo sc = AiOfficeAndCrossSheetEngine.InspectSheetSchema(ws);

            string rangeSpec = GetStr(tc, "range");
            if (string.IsNullOrEmpty(rangeSpec)) rangeSpec = GetStr(tc, "cell");
            string rowSpec = GetStr(tc, "row");
            int startRow = GetInt(tc, "start_row", 0);
            int endRow = GetInt(tc, "end_row", 0);
            string colSpec = GetStr(tc, "column");
            if (string.IsNullOrEmpty(colSpec)) colSpec = GetStr(tc, "target_col");

            int resolvedCol = ResolveColumnIndex(ws, sc, colSpec);

            // Case 1: Explicit range string (supports comma-separated multi-ranges, "2:2", "C:C", "header", "data", "all")
            if (!string.IsNullOrEmpty(rangeSpec))
            {
                string[] parts = rangeSpec.Split(new char[] { ',', '，', ';' }, StringSplitOptions.RemoveEmptyEntries);
                for (int i = 0; i < parts.Length; i++)
                {
                    string p = parts[i].Trim();
                    int bang = p.LastIndexOf('!');
                    if (bang >= 0 && bang + 1 < p.Length) p = p.Substring(bang + 1).Trim();

                    if (string.Equals(p, "all", StringComparison.OrdinalIgnoreCase) || p == "全表" || p == "全部")
                    {
                        list.Add(ws.Range["A1", maxColLet + safeMaxRow]);
                        continue;
                    }
                    if (string.Equals(p, "header", StringComparison.OrdinalIgnoreCase) || p == "表头")
                    {
                        int hr = sc != null ? sc.HeaderRow : 1;
                        list.Add(ws.Range["A" + hr, maxColLet + hr]);
                        continue;
                    }
                    if (string.Equals(p, "data", StringComparison.OrdinalIgnoreCase) || p == "数据区")
                    {
                        int dsr = sc != null ? sc.DataStartRow : 2;
                        int der = sc != null ? sc.DataEndRow : safeMaxRow;
                        list.Add(ws.Range["A" + dsr, maxColLet + Math.Max(dsr, der)]);
                        continue;
                    }

                    // Whole-row shorthand like "2:2", "2:6", "第2行", "2"
                    Match mRowSpan = Regex.Match(p, @"^(?:第\s*)?(\d+)(?:\s*[:\-~]\s*(\d+))?(?:\s*行)?$");
                    if (mRowSpan.Success)
                    {
                        int r1 = int.Parse(mRowSpan.Groups[1].Value);
                        int r2 = mRowSpan.Groups[2].Success ? int.Parse(mRowSpan.Groups[2].Value) : r1;
                        if (r1 >= 1 && r2 >= r1)
                        {
                            string c1 = resolvedCol > 0 ? ExcelSheetRenderer.ColIndexToLetters(resolvedCol) : "A";
                            string c2 = resolvedCol > 0 ? c1 : maxColLet;
                            list.Add(ws.Range[c1 + r1, c2 + r2]);
                            continue;
                        }
                    }

                    // Whole-column shorthand like "C:C" or "B:D" -> clamp to safeMaxRow so UsedRange doesn't explode to 1,048,576 rows
                    Match mColSpan = Regex.Match(p, @"^\$?([A-Za-z]{1,3})\s*:\s*\$?([A-Za-z]{1,3})$");
                    if (mColSpan.Success)
                    {
                        string c1 = mColSpan.Groups[1].Value.ToUpperInvariant();
                        string c2 = mColSpan.Groups[2].Value.ToUpperInvariant();
                        list.Add(ws.Range[c1 + "1", c2 + safeMaxRow]);
                        continue;
                    }

                    try
                    {
                        list.Add(ws.Range[p]);
                    }
                    catch { }
                }
                if (list.Count > 0) return list;
            }

            // Case 2: row / start_row..end_row (optionally intersected with column)
            List<int[]> rowIntervals = ParseRowIntervals(rowSpec, startRow, endRow);
            if (rowIntervals.Count > 0)
            {
                string c1 = resolvedCol > 0 ? ExcelSheetRenderer.ColIndexToLetters(resolvedCol) : "A";
                string c2 = resolvedCol > 0 ? c1 : maxColLet;
                for (int i = 0; i < rowIntervals.Count; i++)
                {
                    int r1 = Math.Max(1, rowIntervals[i][0]);
                    int r2 = Math.Max(r1, rowIntervals[i][1]);
                    list.Add(ws.Range[c1 + r1, c2 + r2]);
                }
                return list;
            }

            // Case 3: column only -> apply to data rows (or 1..safeMaxRow if include_header)
            if (resolvedCol > 0)
            {
                string cLet = ExcelSheetRenderer.ColIndexToLetters(resolvedCol);
                bool incHdr = GetBool(tc, "include_header");
                int r1 = incHdr ? (sc != null ? sc.HeaderRow : 1) : (sc != null ? sc.DataStartRow : 1);
                int r2 = Math.Max(r1, safeMaxRow);
                list.Add(ws.Range[cLet + r1, cLet + r2]);
                return list;
            }

            // Case 4: Fallback to current Excel Selection if on same sheet, else full used table
            try
            {
                Excel.Range sel = ws.Application.Selection as Excel.Range;
                if (sel != null && sel.Worksheet != null && sel.Worksheet.Name == ws.Name)
                {
                    list.Add(sel);
                    return list;
                }
            }
            catch { }

            list.Add(ws.Range["A1", maxColLet + safeMaxRow]);
            return list;
        }

        private static List<int[]> ParseRowIntervals(string rowSpec, int startRow, int endRow)
        {
            List<int[]> res = new List<int[]>();
            if (!string.IsNullOrEmpty(rowSpec) && rowSpec != "0")
            {
                string[] tokens = rowSpec.Split(new char[] { ',', '，', ';', '、' }, StringSplitOptions.RemoveEmptyEntries);
                for (int i = 0; i < tokens.Length; i++)
                {
                    string t = Regex.Replace(tokens[i], @"[第行rowROW\s]", "");
                    Match m = Regex.Match(t, @"^(\d+)(?:[:\-~](\d+))?$");
                    if (m.Success)
                    {
                        int r1 = int.Parse(m.Groups[1].Value);
                        int r2 = m.Groups[2].Success ? int.Parse(m.Groups[2].Value) : r1;
                        if (r1 >= 1) res.Add(new int[] { r1, Math.Max(r1, r2) });
                    }
                }
            }
            if (res.Count == 0 && startRow >= 1)
            {
                res.Add(new int[] { startRow, Math.Max(startRow, endRow >= 1 ? endRow : startRow) });
            }
            return res;
        }

        private static bool TryParseFlexibleColor(string rawColor, out int oleColor, out bool isClear)
        {
            oleColor = 0;
            isClear = false;
            if (string.IsNullOrEmpty(rawColor)) return false;
            string s = rawColor.Trim().ToLowerInvariant();
            if (s == "none" || s == "clear" || s == "transparent" || s == "无" || s == "无填充" || s == "清除" || s == "透明")
            {
                isClear = true;
                return true;
            }

            // Hex #RRGGBB or #RGB
            Match mHex6 = Regex.Match(s, @"^#?([0-9a-f]{6})$");
            if (mHex6.Success)
            {
                string h = mHex6.Groups[1].Value;
                int r = Convert.ToInt32(h.Substring(0, 2), 16);
                int g = Convert.ToInt32(h.Substring(2, 2), 16);
                int b = Convert.ToInt32(h.Substring(4, 2), 16);
                oleColor = ColorTranslator.ToOle(Color.FromArgb(r, g, b));
                return true;
            }
            Match mHex3 = Regex.Match(s, @"^#([0-9a-f]{3})$");
            if (mHex3.Success)
            {
                string h = mHex3.Groups[1].Value;
                int r = Convert.ToInt32(new string(h[0], 2), 16);
                int g = Convert.ToInt32(new string(h[1], 2), 16);
                int b = Convert.ToInt32(new string(h[2], 2), 16);
                oleColor = ColorTranslator.ToOle(Color.FromArgb(r, g, b));
                return true;
            }
            Match mRgb = Regex.Match(s, @"rgb\s*\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*\)");
            if (mRgb.Success)
            {
                int r = Math.Min(255, int.Parse(mRgb.Groups[1].Value));
                int g = Math.Min(255, int.Parse(mRgb.Groups[2].Value));
                int b = Math.Min(255, int.Parse(mRgb.Groups[3].Value));
                oleColor = ColorTranslator.ToOle(Color.FromArgb(r, g, b));
                return true;
            }

            Color c;
            if (s == "red" || s == "红" || s == "红色" || s == "红字") c = Color.FromArgb(220, 38, 38);
            else if (s == "darkred" || s == "深红" || s == "暗红") c = Color.FromArgb(153, 27, 27);
            else if (s == "lightred" || s == "pink" || s == "浅红" || s == "粉" || s == "粉色" || s == "粉红") c = Color.FromArgb(254, 226, 226);
            else if (s == "green" || s == "绿" || s == "绿色" || s == "绿字" || s == "翠绿") c = Color.FromArgb(22, 163, 74);
            else if (s == "darkgreen" || s == "深绿" || s == "墨绿") c = Color.FromArgb(20, 83, 45);
            else if (s == "lightgreen" || s == "浅绿" || s == "淡绿") c = Color.FromArgb(220, 252, 231);
            else if (s == "blue" || s == "蓝" || s == "蓝色" || s == "蓝字") c = Color.FromArgb(37, 99, 235);
            else if (s == "darkblue" || s == "navy" || s == "深蓝" || s == "藏青") c = Color.FromArgb(30, 58, 138);
            else if (s == "lightblue" || s == "skyblue" || s == "浅蓝" || s == "淡蓝" || s == "天蓝") c = Color.FromArgb(219, 234, 254);
            else if (s == "yellow" || s == "黄" || s == "黄色") c = Color.FromArgb(234, 179, 8);
            else if (s == "lightyellow" || s == "浅黄" || s == "淡黄" || s == "米黄") c = Color.FromArgb(254, 249, 195);
            else if (s == "gold" || s == "金" || s == "金色" || s == "金黄") c = Color.FromArgb(217, 119, 6);
            else if (s == "orange" || s == "橙" || s == "橙色" || s == "橘色") c = Color.FromArgb(234, 88, 12);
            else if (s == "purple" || s == "violet" || s == "紫" || s == "紫色") c = Color.FromArgb(124, 58, 237);
            else if (s == "lightpurple" || s == "浅紫" || s == "淡紫") c = Color.FromArgb(237, 233, 254);
            else if (s == "cyan" || s == "teal" || s == "青" || s == "青色") c = Color.FromArgb(13, 148, 136);
            else if (s == "gray" || s == "grey" || s == "灰" || s == "灰色") c = Color.FromArgb(100, 116, 139);
            else if (s == "lightgray" || s == "lightgrey" || s == "浅灰" || s == "淡灰") c = Color.FromArgb(241, 245, 249);
            else if (s == "darkgray" || s == "深灰") c = Color.FromArgb(51, 65, 85);
            else if (s == "white" || s == "白" || s == "白色") c = Color.White;
            else if (s == "black" || s == "default" || s == "黑" || s == "黑色" || s == "默认") c = Color.Black;
            else
            {
                try
                {
                    c = Color.FromName(rawColor.Trim());
                    if (!c.IsKnownColor && c.A == 0 && c.R == 0 && c.G == 0 && c.B == 0) return false;
                }
                catch { return false; }
            }

            oleColor = ColorTranslator.ToOle(c);
            return true;
        }

        private static string NormalizeNumberFormat(string nf)
        {
            if (string.IsNullOrEmpty(nf)) return "";
            string s = nf.Trim();
            if (s == "百分比" || s == "percent") return "0.00%";
            if (s == "千分位" || s == "currency_num") return "#,##0.00";
            if (s == "货币" || s == "人民币" || s == "金额") return "¥#,##0.00";
            if (s == "整数" || s == "int") return "#,##0";
            if (s == "日期" || s == "date") return "yyyy-mm-dd";
            if (s == "文本" || s == "text") return "@";
            return s;
        }

        private static void ApplyInlineFormattingToRange(Excel.Range rng, Dictionary<string, object> tc, List<string> appliedNotes)
        {
            if (rng == null || tc == null) return;

            string fColorStr = GetStr(tc, "font_color");
            int fOle; bool fClear;
            if (TryParseFlexibleColor(fColorStr, out fOle, out fClear))
            {
                rng.Font.Color = fClear ? ColorTranslator.ToOle(Color.Black) : fOle;
                if (appliedNotes != null) appliedNotes.Add("字体颜色=" + fColorStr);
            }

            string bgStr = GetStr(tc, "bg_color");
            if (string.IsNullOrEmpty(bgStr)) bgStr = GetStr(tc, "fill_color");
            int bgOle; bool bgClear;
            if (TryParseFlexibleColor(bgStr, out bgOle, out bgClear))
            {
                if (bgClear) rng.Interior.ColorIndex = Excel.XlColorIndex.xlColorIndexNone;
                else rng.Interior.Color = bgOle;
                if (appliedNotes != null) appliedNotes.Add("背景色=" + bgStr);
            }

            bool bVal;
            if (TryGetNullableBool(tc, "bold", out bVal))
            {
                rng.Font.Bold = bVal;
                if (appliedNotes != null) appliedNotes.Add(bVal ? "加粗" : "取消加粗");
            }
            if (TryGetNullableBool(tc, "italic", out bVal))
            {
                rng.Font.Italic = bVal;
                if (appliedNotes != null) appliedNotes.Add(bVal ? "斜体" : "取消斜体");
            }
            if (TryGetNullableBool(tc, "underline", out bVal))
            {
                rng.Font.Underline = bVal ? Excel.XlUnderlineStyle.xlUnderlineStyleSingle : Excel.XlUnderlineStyle.xlUnderlineStyleNone;
                if (appliedNotes != null) appliedNotes.Add(bVal ? "下划线" : "取消下划线");
            }
            if (TryGetNullableBool(tc, "strikethrough", out bVal))
            {
                rng.Font.Strikethrough = bVal;
            }

            double fSize = GetDouble(tc, "font_size", 0);
            if (fSize >= 6 && fSize <= 72)
            {
                rng.Font.Size = fSize;
                if (appliedNotes != null) appliedNotes.Add("字号=" + fSize);
            }

            string fName = GetStr(tc, "font_name");
            if (!string.IsNullOrEmpty(fName))
            {
                try { rng.Font.Name = fName; if (appliedNotes != null) appliedNotes.Add("字体=" + fName); } catch { }
            }

            string nf = NormalizeNumberFormat(GetStr(tc, "number_format"));
            if (!string.IsNullOrEmpty(nf))
            {
                try { rng.NumberFormat = nf; if (appliedNotes != null) appliedNotes.Add("数字格式=" + nf); } catch { }
            }

            string align = GetStr(tc, "align").ToLowerInvariant();
            if (align == "left" || align == "左对齐" || align == "居左")
            {
                rng.HorizontalAlignment = Excel.XlHAlign.xlHAlignLeft;
                if (appliedNotes != null) appliedNotes.Add("左对齐");
            }
            else if (align == "center" || align == "居中" || align == "水平居中")
            {
                rng.HorizontalAlignment = Excel.XlHAlign.xlHAlignCenter;
                if (appliedNotes != null) appliedNotes.Add("居中对齐");
            }
            else if (align == "right" || align == "右对齐" || align == "居右")
            {
                rng.HorizontalAlignment = Excel.XlHAlign.xlHAlignRight;
                if (appliedNotes != null) appliedNotes.Add("右对齐");
            }

            string valign = GetStr(tc, "valign").ToLowerInvariant();
            if (valign == "top") rng.VerticalAlignment = Excel.XlVAlign.xlVAlignTop;
            else if (valign == "middle" || valign == "center") rng.VerticalAlignment = Excel.XlVAlign.xlVAlignCenter;
            else if (valign == "bottom") rng.VerticalAlignment = Excel.XlVAlign.xlVAlignBottom;

            if (TryGetNullableBool(tc, "wrap_text", out bVal))
            {
                rng.WrapText = bVal;
                if (appliedNotes != null && bVal) appliedNotes.Add("自动换行");
            }

            string borders = GetStr(tc, "borders").ToLowerInvariant();
            if (borders == "all" || borders == "grid" || borders == "全部边框")
            {
                rng.Borders.LineStyle = Excel.XlLineStyle.xlContinuous;
                rng.Borders.Color = ColorTranslator.ToOle(Color.FromArgb(148, 163, 184));
                if (appliedNotes != null) appliedNotes.Add("网格边框");
            }
            else if (borders == "box" || borders == "outline" || borders == "外框")
            {
                rng.BorderAround2(Excel.XlLineStyle.xlContinuous, Excel.XlBorderWeight.xlMedium, Excel.XlColorIndex.xlColorIndexAutomatic, Type.Missing, Type.Missing);
                if (appliedNotes != null) appliedNotes.Add("外粗框");
            }
            else if (borders == "thick_bottom")
            {
                rng.Borders[Excel.XlBordersIndex.xlEdgeBottom].LineStyle = Excel.XlLineStyle.xlContinuous;
                rng.Borders[Excel.XlBordersIndex.xlEdgeBottom].Weight = Excel.XlBorderWeight.xlMedium;
                if (appliedNotes != null) appliedNotes.Add("底部粗框");
            }
            else if (borders == "none" || borders == "clear" || borders == "无边框")
            {
                rng.Borders.LineStyle = Excel.XlLineStyle.xlLineStyleNone;
                if (appliedNotes != null) appliedNotes.Add("清除边框");
            }

            if (TryGetNullableBool(tc, "merge", out bVal))
            {
                bool prevAlerts = rng.Application.DisplayAlerts;
                rng.Application.DisplayAlerts = false;
                try
                {
                    if (bVal) rng.Merge(false);
                    else rng.UnMerge();
                    if (appliedNotes != null) appliedNotes.Add(bVal ? "合并单元格" : "取消合并");
                }
                finally { rng.Application.DisplayAlerts = prevAlerts; }
            }

            double rHeight = GetDouble(tc, "row_height", 0);
            if (rHeight >= 5 && rHeight <= 400)
            {
                rng.Rows.RowHeight = rHeight;
                if (appliedNotes != null) appliedNotes.Add("行高=" + rHeight);
            }

            double cWidth = GetDouble(tc, "col_width", 0);
            if (cWidth >= 2 && cWidth <= 250)
            {
                rng.Columns.ColumnWidth = cWidth;
                if (appliedNotes != null) appliedNotes.Add("列宽=" + cWidth);
            }

            if (GetBool(tc, "autofit"))
            {
                rng.Columns.AutoFit();
                if (appliedNotes != null) appliedNotes.Add("自适应列宽");
            }
        }

        #endregion

        private static string ExecuteSingleAgentTool(
            CoreEngineController controller,
            Excel.Application app,
            Dictionary<string, SheetReportBinding> bindings,
            AiLlmConfig cfg,
            Dictionary<string, object> tc,
            out string inspectRowsText
        )
        {
            inspectRowsText = "";
            string tool = GetStr(tc, "tool").ToLowerInvariant();
            if (app.Workbooks.Count == 0) app.Workbooks.Add(Type.Missing);
            Excel.Workbook wb = app.ActiveWorkbook;

            // --- 1. excel_format_range: Arbitrary Row / Column / Cell / Range Styling ---
            if (tool == "excel_format_range")
            {
                Excel.Worksheet ws = ResolveWorksheet(app, wb, GetStr(tc, "sheet_name"), false);
                if (ws == null) return "未找到目标工作表。";
                ((Excel._Worksheet)ws).Activate();

                List<Excel.Range> ranges = ResolveTargetRanges(ws, tc);
                if (ranges.Count == 0) return "未能解析目标单元格或行区域。";

                List<string> addrLabels = new List<string>();
                List<string> styleNotes = new List<string>();
                for (int i = 0; i < ranges.Count; i++)
                {
                    Excel.Range r = ranges[i];
                    addrLabels.Add(r.Address[false, false, Excel.XlReferenceStyle.xlA1, Type.Missing, Type.Missing]);
                    ApplyInlineFormattingToRange(r, tc, i == 0 ? styleNotes : null);
                }
                return string.Format("已在工作表 [{0}] 区域 [{1}] 应用格式：{2}",
                    ws.Name, string.Join(", ", addrLabels.ToArray()),
                    styleNotes.Count > 0 ? string.Join("、", styleNotes.ToArray()) : "样式已更新");
            }

            // --- 2. excel_set_values: Write Cell / Row / 2D Block / Find & Replace ---
            if (tool == "excel_set_values")
            {
                Excel.Worksheet ws = ResolveWorksheet(app, wb, GetStr(tc, "sheet_name"), false);
                if (ws == null) return "未找到目标工作表。";
                ((Excel._Worksheet)ws).Activate();

                string findTxt = GetStr(tc, "find_text");
                if (!string.IsNullOrEmpty(findTxt))
                {
                    string repTxt = tc.ContainsKey("replace_text") && tc["replace_text"] != null ? Convert.ToString(tc["replace_text"]) : "";
                    List<Excel.Range> searchRanges = ResolveTargetRanges(ws, tc);
                    int replacedCnt = 0;
                    for (int idx = 0; idx < searchRanges.Count; idx++)
                    {
                        Excel.Range sr = searchRanges[idx];
                        int rCnt = sr.Rows.Count;
                        int cCnt = sr.Columns.Count;
                        for (int r = 1; r <= rCnt; r++)
                        {
                            for (int c = 1; c <= cCnt; c++)
                            {
                                Excel.Range cell = (Excel.Range)sr.Cells[r, c];
                                string cur = Convert.ToString(cell.Value2 ?? "");
                                if (cur.IndexOf(findTxt, StringComparison.OrdinalIgnoreCase) >= 0)
                                {
                                    cell.Value2 = Regex.Replace(cur, Regex.Escape(findTxt), repTxt, RegexOptions.IgnoreCase);
                                    ApplyInlineFormattingToRange(cell, tc, null);
                                    replacedCnt++;
                                }
                            }
                        }
                    }
                    return string.Format("已在 [{0}] 将『{1}』替换为『{2}』，共更新 {3} 处单元格", ws.Name, findTxt, repTxt, replacedCnt);
                }

                List<Excel.Range> targets = ResolveTargetRanges(ws, tc);
                if (targets.Count == 0) return "未找到写入区域。";
                Excel.Range firstTarget = targets[0];

                ArrayList arr2d = tc.ContainsKey("values_2d") ? tc["values_2d"] as ArrayList : null;
                if (arr2d != null && arr2d.Count > 0)
                {
                    int startR = firstTarget.Row;
                    int startC = firstTarget.Column;
                    if (arr2d[0] is ArrayList)
                    {
                        int rows = arr2d.Count;
                        int cols = 0;
                        for (int r = 0; r < rows; r++)
                        {
                            ArrayList sub = arr2d[r] as ArrayList;
                            if (sub != null && sub.Count > cols) cols = sub.Count;
                        }
                        for (int r = 0; r < rows; r++)
                        {
                            ArrayList sub = arr2d[r] as ArrayList;
                            if (sub == null) continue;
                            for (int c = 0; c < sub.Count; c++)
                            {
                                WriteSmartScalarToCell((Excel.Range)ws.Cells[startR + r, startC + c], sub[c]);
                            }
                        }
                        Excel.Range writtenRng = ws.Range[ExcelSheetRenderer.ToA1(startR, startC), ExcelSheetRenderer.ToA1(startR + rows - 1, startC + Math.Max(1, cols) - 1)];
                        ApplyInlineFormattingToRange(writtenRng, tc, null);
                        ws.Columns.AutoFit();
                        return string.Format("已在 [{0}!{1}] 批量写入 {2} 行 × {3} 列数据",
                            ws.Name, writtenRng.Address[false, false, Excel.XlReferenceStyle.xlA1, Type.Missing, Type.Missing], rows, cols);
                    }
                    else
                    {
                        // 1D row array written horizontally starting at startR, startC
                        for (int c = 0; c < arr2d.Count; c++)
                        {
                            WriteSmartScalarToCell((Excel.Range)ws.Cells[startR, startC + c], arr2d[c]);
                        }
                        Excel.Range writtenRow = ws.Range[ExcelSheetRenderer.ToA1(startR, startC), ExcelSheetRenderer.ToA1(startR, startC + arr2d.Count - 1)];
                        ApplyInlineFormattingToRange(writtenRow, tc, null);
                        ws.Columns.AutoFit();
                        return string.Format("已在 [{0}!{1}] 写入整行 {2} 个单元格数据",
                            ws.Name, writtenRow.Address[false, false, Excel.XlReferenceStyle.xlA1, Type.Missing, Type.Missing], arr2d.Count);
                    }
                }

                object rawVal = tc.ContainsKey("value") ? tc["value"] : null;
                List<string> writtenAddrs = new List<string>();
                for (int i = 0; i < targets.Count; i++)
                {
                    WriteSmartScalarToRange(targets[i], rawVal);
                    ApplyInlineFormattingToRange(targets[i], tc, null);
                    writtenAddrs.Add(targets[i].Address[false, false, Excel.XlReferenceStyle.xlA1, Type.Missing, Type.Missing]);
                }
                return string.Format("已在 [{0}!{1}] 写入内容：{2}", ws.Name, string.Join(", ", writtenAddrs.ToArray()), Convert.ToString(rawVal ?? ""));
            }

            // --- 3. excel_read_range: Multi-Turn Range Inspector ---
            if (tool == "excel_read_range")
            {
                Excel.Worksheet ws = ResolveWorksheet(app, wb, GetStr(tc, "sheet_name"), false);
                if (ws == null) return "未找到要读取的工作表。";
                List<Excel.Range> ranges = ResolveTargetRanges(ws, tc);
                StringBuilder sb = new StringBuilder();
                int emitted = 0;
                for (int idx = 0; idx < ranges.Count; idx++)
                {
                    Excel.Range r = ranges[idx];
                    int rStart = r.Row;
                    int cStart = r.Column;
                    int rCnt = Math.Min(r.Rows.Count, 80);
                    int cCnt = Math.Min(r.Columns.Count, 20);
                    for (int rr = 0; rr < rCnt && emitted < 100; rr++)
                    {
                        List<string> cells = new List<string>();
                        for (int cc = 0; cc < cCnt; cc++)
                        {
                            Excel.Range cell = (Excel.Range)ws.Cells[rStart + rr, cStart + cc];
                            string addr = ExcelSheetRenderer.ColIndexToLetters(cStart + cc) + (rStart + rr);
                            string val = Convert.ToString(cell.Value2 ?? "");
                            cells.Add(addr + "=" + val);
                        }
                        sb.AppendLine("第" + (rStart + rr) + "行: " + string.Join("\t", cells.ToArray()));
                        emitted++;
                    }
                }
                inspectRowsText = sb.ToString();
                return string.Format("已读取工作表 [{0}] 共 {1} 行单元格明细", ws.Name, emitted);
            }

            // --- 4. excel_write_formula: Single-Cell Summary Formula OR Full-Column AutoFill ---
            if (tool == "excel_write_formula")
            {
                Excel.Worksheet ws = ResolveWorksheet(app, wb, GetStr(tc, "sheet_name"), false);
                if (ws == null) return "未找到目标工作表。";
                ((Excel._Worksheet)ws).Activate();

                string formula = GetStr(tc, "formula").Trim();
                if (string.IsNullOrEmpty(formula)) formula = GetStr(tc, "value").Trim();
                if (string.IsNullOrEmpty(formula)) return "未提供公式表达式。";
                if (!formula.StartsWith("=")) formula = "=" + formula;

                string explicitCell = GetStr(tc, "cell");
                if (string.IsNullOrEmpty(explicitCell)) explicitCell = GetStr(tc, "range");
                // If explicit cell/range with row number is given and header_name is empty, write directly to that cell/range!
                if (!string.IsNullOrEmpty(explicitCell) && Regex.IsMatch(explicitCell, @"\d") && string.IsNullOrEmpty(GetStr(tc, "header_name")))
                {
                    Excel.Range targetRng = ws.Range[explicitCell];
                    if (targetRng.Rows.Count > 1 && targetRng.Columns.Count == 1)
                    {
                        Excel.Range topC = (Excel.Range)targetRng.Cells[1, 1];
                        topC.Formula = formula;
                        topC.AutoFill(targetRng, Excel.XlAutoFillType.xlFillDefault);
                    }
                    else
                    {
                        targetRng.Formula = formula;
                    }
                    ApplyInlineFormattingToRange(targetRng, tc, null);
                    ws.Columns.AutoFit();
                    return string.Format("已在 [{0}!{1}] 写入公式 `{2}`", ws.Name, explicitCell, formula);
                }

                SheetSchemaInfo sc = AiOfficeAndCrossSheetEngine.InspectSheetSchema(ws);
                int startRow = sc != null ? sc.DataStartRow : 2;
                int hdrRow = sc != null ? sc.HeaderRow : 1;
                int endRow = sc != null ? sc.DataEndRow : Math.Max(2, startRow);

                string tColStr = GetStr(tc, "target_col");
                if (string.IsNullOrEmpty(tColStr)) tColStr = GetStr(tc, "column");
                int destCol = ResolveColumnIndex(ws, sc, tColStr);
                if (destCol <= 0)
                {
                    int lr, lc;
                    GetEffectiveSheetBounds(ws, out lr, out lc);
                    destCol = sc != null && sc.Columns.Count > 0 ? sc.Columns[sc.Columns.Count - 1].ColIndex + 1 : (lc + 1);
                }
                string colLet = ExcelSheetRenderer.ColIndexToLetters(destCol);
                string hdrTitle = GetStr(tc, "header_name");
                if (string.IsNullOrEmpty(hdrTitle)) hdrTitle = "AI计算列";

                Excel.Range hc = (Excel.Range)ws.Cells[hdrRow, destCol];
                hc.Value2 = hdrTitle;
                hc.Font.Bold = true;
                hc.Interior.Color = ColorTranslator.ToOle(Color.FromArgb(237, 233, 254));
                hc.Font.Color = ColorTranslator.ToOle(Color.FromArgb(91, 33, 182));
                AiOfficeAndCrossSheetEngine.AttachHoverLogicComment(hc, string.Format("【字段】{0} (Gemini Agent 生成公式)\r\n【Excel公式】{1}", hdrTitle, formula));

                Excel.Range topCell = (Excel.Range)ws.Cells[startRow, destCol];
                topCell.Formula = formula;
                if (endRow > startRow)
                {
                    Excel.Range fillRng = ws.Range[colLet + startRow, colLet + endRow];
                    topCell.AutoFill(fillRng, Excel.XlAutoFillType.xlFillDefault);
                    fillRng.Borders.LineStyle = Excel.XlLineStyle.xlContinuous;
                    fillRng.Borders.Color = ColorTranslator.ToOle(Color.FromArgb(203, 213, 225));
                    ApplyInlineFormattingToRange(fillRng, tc, null);
                }
                else
                {
                    ApplyInlineFormattingToRange(topCell, tc, null);
                }
                ws.Columns.AutoFit();
                return string.Format("已在 [{0}!{1}{2}] 写入公式 `{3}` 并自动填充至第 {4} 行", ws.Name, colLet, startRow, formula, endRow);
            }

            // --- 5. excel_row_col_op: Insert / Delete / Clear / Copy / Hide / Deduplicate Rows & Columns ---
            if (tool == "excel_row_col_op")
            {
                Excel.Worksheet ws = ResolveWorksheet(app, wb, GetStr(tc, "sheet_name"), false);
                if (ws == null) return "未找到目标工作表。";
                ((Excel._Worksheet)ws).Activate();

                string act = GetStr(tc, "action").ToLowerInvariant();
                if (string.IsNullOrEmpty(act)) act = GetStr(tc, "mode").ToLowerInvariant();
                int cnt = Math.Max(1, Math.Min(200, GetInt(tc, "count", 1)));
                SheetSchemaInfo sc = AiOfficeAndCrossSheetEngine.InspectSheetSchema(ws);

                if (act == "insert_row" || act == "add_row")
                {
                    List<int[]> rows = ParseRowIntervals(GetStr(tc, "row"), GetInt(tc, "start_row", 0), GetInt(tc, "end_row", 0));
                    int atRow = rows.Count > 0 ? rows[0][0] : 2;
                    for (int i = 0; i < cnt; i++)
                    {
                        ((Excel.Range)ws.Rows[atRow]).Insert(Excel.XlInsertShiftDirection.xlShiftDown, Type.Missing);
                    }
                    return string.Format("已在 [{0}] 第 {1} 行处插入 {2} 行", ws.Name, atRow, cnt);
                }

                if (act == "delete_row" || act == "remove_row")
                {
                    List<int[]> rows = ParseRowIntervals(GetStr(tc, "row"), GetInt(tc, "start_row", 0), GetInt(tc, "end_row", 0));
                    if (rows.Count == 0) return "未指定要删除的行号。";
                    // Sort intervals descending so bottom rows are deleted first without shifting earlier indices!
                    rows.Sort(delegate(int[] a, int[] b) { return b[0].CompareTo(a[0]); });
                    int deletedTotal = 0;
                    for (int i = 0; i < rows.Count; i++)
                    {
                        for (int r = rows[i][1]; r >= rows[i][0]; r--)
                        {
                            ((Excel.Range)ws.Rows[r]).Delete(Excel.XlDeleteShiftDirection.xlShiftUp);
                            deletedTotal++;
                        }
                    }
                    return string.Format("已在 [{0}] 删除 {1} 行", ws.Name, deletedTotal);
                }

                if (act == "insert_col" || act == "add_col")
                {
                    int cIdx = ResolveColumnIndex(ws, sc, GetStr(tc, "column"));
                    if (cIdx <= 0) cIdx = 1;
                    for (int i = 0; i < cnt; i++)
                    {
                        ((Excel.Range)ws.Columns[cIdx]).Insert(Excel.XlInsertShiftDirection.xlShiftToRight, Type.Missing);
                    }
                    string hdr = GetStr(tc, "header_name");
                    if (!string.IsNullOrEmpty(hdr))
                    {
                        int hr = sc != null ? sc.HeaderRow : 1;
                        ((Excel.Range)ws.Cells[hr, cIdx]).Value2 = hdr;
                        ((Excel.Range)ws.Cells[hr, cIdx]).Font.Bold = true;
                    }
                    return string.Format("已在 [{0}] 第 {1} 列插入 {2} 列", ws.Name, ExcelSheetRenderer.ColIndexToLetters(cIdx), cnt);
                }

                if (act == "delete_col" || act == "remove_col")
                {
                    int cIdx = ResolveColumnIndex(ws, sc, GetStr(tc, "column"));
                    if (cIdx <= 0) return "未找到要删除的列：" + GetStr(tc, "column");
                    string cLet = ExcelSheetRenderer.ColIndexToLetters(cIdx);
                    for (int i = 0; i < cnt; i++)
                    {
                        ((Excel.Range)ws.Columns[cIdx]).Delete(Excel.XlDeleteShiftDirection.xlShiftToLeft);
                    }
                    return string.Format("已在 [{0}] 删除列 {1}", ws.Name, cLet);
                }

                if (act == "hide_row" || act == "unhide_row")
                {
                    List<int[]> rows = ParseRowIntervals(GetStr(tc, "row"), GetInt(tc, "start_row", 0), GetInt(tc, "end_row", 0));
                    bool hide = (act == "hide_row");
                    for (int i = 0; i < rows.Count; i++)
                    {
                        ws.Range["A" + rows[i][0], "A" + rows[i][1]].EntireRow.Hidden = hide;
                    }
                    return string.Format("已在 [{0}] {1}指定行", ws.Name, hide ? "隐藏" : "取消隐藏");
                }

                if (act == "hide_col" || act == "unhide_col")
                {
                    int cIdx = ResolveColumnIndex(ws, sc, GetStr(tc, "column"));
                    if (cIdx <= 0) return "未找到目标列。";
                    bool hide = (act == "hide_col");
                    ((Excel.Range)ws.Columns[cIdx]).Hidden = hide;
                    return string.Format("已在 [{0}] {1}列 {2}", ws.Name, hide ? "隐藏" : "取消隐藏", ExcelSheetRenderer.ColIndexToLetters(cIdx));
                }

                if (act == "copy_range")
                {
                    List<Excel.Range> srcRanges = ResolveTargetRanges(ws, tc);
                    if (srcRanges.Count == 0) return "未找到源复制区域。";
                    string destSheetName = GetStr(tc, "new_name");
                    if (string.IsNullOrEmpty(destSheetName)) destSheetName = GetStr(tc, "target_sheet");
                    Excel.Worksheet dstWs = !string.IsNullOrEmpty(destSheetName) ? ResolveWorksheet(app, wb, destSheetName, true) : ws;
                    string destCell = GetStr(tc, "cell");
                    if (string.IsNullOrEmpty(destCell)) destCell = "A1";
                    srcRanges[0].Copy(dstWs.Range[destCell]);
                    dstWs.Columns.AutoFit();
                    return string.Format("已将 [{0}!{1}] 复制到 [{2}!{3}]",
                        ws.Name, srcRanges[0].Address[false, false, Excel.XlReferenceStyle.xlA1, Type.Missing, Type.Missing], dstWs.Name, destCell);
                }

                if (act == "deduplicate")
                {
                    return AiOfficeAndCrossSheetEngine.OneClickSmartCleanActiveSheet(ws);
                }

                // clear_contents / clear_formats / clear_all
                List<Excel.Range> clrRanges = ResolveTargetRanges(ws, tc);
                for (int i = 0; i < clrRanges.Count; i++)
                {
                    if (act == "clear_formats") clrRanges[i].ClearFormats();
                    else if (act == "clear_all") { clrRanges[i].ClearComments(); clrRanges[i].Clear(); }
                    else clrRanges[i].ClearContents();
                }
                return string.Format("已在 [{0}] 执行 {1}", ws.Name, act);
            }

            // --- 6. excel_sort_filter: Native Excel Sort & AutoFilter ---
            if (tool == "excel_sort_filter")
            {
                Excel.Worksheet ws = ResolveWorksheet(app, wb, GetStr(tc, "sheet_name"), false);
                if (ws == null) return "未找到目标工作表。";
                ((Excel._Worksheet)ws).Activate();

                string act = GetStr(tc, "action").ToLowerInvariant();
                if (string.IsNullOrEmpty(act)) act = GetStr(tc, "mode").ToLowerInvariant();

                if (act == "clear_filter" || act == "unfilter")
                {
                    try
                    {
                        if (ws.FilterMode) ws.ShowAllData();
                        ws.AutoFilterMode = false;
                    }
                    catch { }
                    return string.Format("已清除工作表 [{0}] 的筛选状态，恢复显示全部数据行", ws.Name);
                }

                SheetSchemaInfo sc = AiOfficeAndCrossSheetEngine.InspectSheetSchema(ws);
                int lr, lc;
                GetEffectiveSheetBounds(ws, out lr, out lc);
                int hdrRow = sc != null ? sc.HeaderRow : 1;
                int endRow = sc != null ? Math.Max(sc.DataEndRow, lr) : lr;
                int cIdx = ResolveColumnIndex(ws, sc, GetStr(tc, "column"));
                if (cIdx <= 0) cIdx = 1;

                Excel.Range tableRng = ws.Range["A" + hdrRow, ExcelSheetRenderer.ColIndexToLetters(lc) + endRow];

                if (act == "filter")
                {
                    string op = GetStr(tc, "operator");
                    string crit = GetStr(tc, "criteria");
                    if (string.IsNullOrEmpty(crit)) crit = GetStr(tc, "value");
                    string filterExpr = BuildAutoFilterCriteria(op, crit);
                    tableRng.AutoFilter(cIdx, filterExpr, Excel.XlAutoFilterOperator.xlAnd, Type.Missing, true);
                    return string.Format("已在 [{0}] 按第 {1} 列执行筛选：{2}", ws.Name, ExcelSheetRenderer.ColIndexToLetters(cIdx), filterExpr);
                }

                // Default: sort
                bool desc = GetStr(tc, "order").ToLowerInvariant().StartsWith("desc") || GetStr(tc, "order").IndexOf("降") >= 0;
                Excel.Range keyCell = (Excel.Range)ws.Cells[hdrRow + 1, cIdx];
                tableRng.Sort(
                    keyCell,
                    desc ? Excel.XlSortOrder.xlDescending : Excel.XlSortOrder.xlAscending,
                    Type.Missing, Type.Missing, Excel.XlSortOrder.xlAscending,
                    Type.Missing, Excel.XlSortOrder.xlAscending,
                    Excel.XlYesNoGuess.xlYes, Type.Missing, false,
                    Excel.XlSortOrientation.xlSortColumns, Excel.XlSortMethod.xlPinYin,
                    Excel.XlSortDataOption.xlSortNormal, Excel.XlSortDataOption.xlSortNormal, Excel.XlSortDataOption.xlSortNormal
                );
                return string.Format("已在 [{0}] 按列 [{1}] 完成{2}排序", ws.Name, ExcelSheetRenderer.ColIndexToLetters(cIdx), desc ? "降序" : "升序");
            }

            // --- 7. excel_conditional_highlight: Condition-Driven Row / Cell Highlighting ---
            if (tool == "excel_conditional_highlight")
            {
                Excel.Worksheet ws = ResolveWorksheet(app, wb, GetStr(tc, "sheet_name"), false);
                if (ws == null) return "未找到目标工作表。";
                ((Excel._Worksheet)ws).Activate();

                SheetSchemaInfo sc = AiOfficeAndCrossSheetEngine.InspectSheetSchema(ws);
                int lr, lc;
                GetEffectiveSheetBounds(ws, out lr, out lc);
                int startR = sc != null ? sc.DataStartRow : 2;
                int endR = sc != null ? sc.DataEndRow : lr;
                int cIdx = ResolveColumnIndex(ws, sc, GetStr(tc, "column"));
                if (cIdx <= 0) cIdx = 1;

                string op = GetStr(tc, "operator").ToLowerInvariant();
                if (string.IsNullOrEmpty(op)) op = "=";
                string crit = GetStr(tc, "criteria");
                if (string.IsNullOrEmpty(crit)) crit = GetStr(tc, "value");
                bool entireRow = !tc.ContainsKey("entire_row") || GetBool(tc, "entire_row");

                // Default highlight colors if none specified
                if (string.IsNullOrEmpty(GetStr(tc, "font_color")) && string.IsNullOrEmpty(GetStr(tc, "bg_color")))
                {
                    tc["bg_color"] = "#FEF3C7";
                    tc["font_color"] = "#B45309";
                }

                HashSet<int> matchedRows = EvaluateMatchingRows(ws, startR, endR, cIdx, op, crit);
                string lastColLet = ExcelSheetRenderer.ColIndexToLetters(Math.Max(1, lc));
                foreach (int r in matchedRows)
                {
                    Excel.Range target = entireRow
                        ? ws.Range["A" + r, lastColLet + r]
                        : (Excel.Range)ws.Cells[r, cIdx];
                    ApplyInlineFormattingToRange(target, tc, null);
                }
                return string.Format("已在 [{0}] 按条件 ({1} {2} {3}) 匹配并高亮了 {4} {5}",
                    ws.Name, ExcelSheetRenderer.ColIndexToLetters(cIdx) + "列", op, crit, matchedRows.Count, entireRow ? "整行" : "个单元格");
            }

            // --- 8. excel_sheet_op: Sheet Lifecycle, Freeze Panes, Comments & Custom Native Charts ---
            if (tool == "excel_sheet_op")
            {
                string act = GetStr(tc, "action").ToLowerInvariant();
                if (string.IsNullOrEmpty(act)) act = GetStr(tc, "mode").ToLowerInvariant();

                if (act == "create_toc")
                {
                    return controller.GenerateWorkbookTocSheet();
                }

                if (act == "create_sheet" || act == "add_sheet")
                {
                    string newName = GetStr(tc, "new_name");
                    if (string.IsNullOrEmpty(newName)) newName = GetStr(tc, "sheet_name");
                    if (string.IsNullOrEmpty(newName)) newName = "新建工作表";
                    Excel.Worksheet created = AiOfficeAndCrossSheetEngine.FindOrCreateSheet(wb, newName);
                    ((Excel._Worksheet)created).Activate();
                    return "已新建并激活工作表 [" + created.Name + "]";
                }

                Excel.Worksheet ws = ResolveWorksheet(app, wb, GetStr(tc, "sheet_name"), false);
                if (ws == null) return "未找到目标工作表。";

                if (act == "rename_sheet")
                {
                    string newName = AiOfficeAndCrossSheetEngine.SanitizeSheetName(GetStr(tc, "new_name"));
                    string oldName = ws.Name;
                    ws.Name = newName;
                    return string.Format("已将工作表 [{0}] 重命名为 [{1}]", oldName, ws.Name);
                }

                if (act == "delete_sheet")
                {
                    if (wb.Worksheets.Count <= 1) return "工作簿至少需保留 1 张工作表，无法删除唯一工作表。";
                    string delName = ws.Name;
                    bool prev = app.DisplayAlerts;
                    app.DisplayAlerts = false;
                    try { ws.Delete(); } finally { app.DisplayAlerts = prev; }
                    return "已删除工作表 [" + delName + "]";
                }

                if (act == "copy_sheet" || act == "duplicate_sheet")
                {
                    ws.Copy(Type.Missing, wb.Worksheets[wb.Worksheets.Count]);
                    Excel.Worksheet copied = (Excel.Worksheet)wb.Worksheets[wb.Worksheets.Count];
                    string newName = GetStr(tc, "new_name");
                    if (!string.IsNullOrEmpty(newName))
                    {
                        try { copied.Name = AiOfficeAndCrossSheetEngine.SanitizeSheetName(newName); } catch { }
                    }
                    return string.Format("已复制工作表 [{0}] 生成副本 [{1}]", ws.Name, copied.Name);
                }

                if (act == "activate_sheet")
                {
                    ((Excel._Worksheet)ws).Activate();
                    return "已切换至工作表 [" + ws.Name + "]";
                }

                if (act == "freeze_panes")
                {
                    ((Excel._Worksheet)ws).Activate();
                    if (app.ActiveWindow != null)
                    {
                        app.ActiveWindow.FreezePanes = false;
                        int splitR = GetInt(tc, "row", 1);
                        int splitC = ResolveColumnIndex(ws, null, GetStr(tc, "column"));
                        app.ActiveWindow.SplitRow = Math.Max(0, splitR);
                        app.ActiveWindow.SplitColumn = Math.Max(0, splitC);
                        app.ActiveWindow.FreezePanes = true;
                    }
                    return "已在 [" + ws.Name + "] 冻结窗格";
                }

                if (act == "unfreeze_panes")
                {
                    ((Excel._Worksheet)ws).Activate();
                    if (app.ActiveWindow != null)
                    {
                        app.ActiveWindow.FreezePanes = false;
                        app.ActiveWindow.SplitRow = 0;
                        app.ActiveWindow.SplitColumn = 0;
                    }
                    return "已取消 [" + ws.Name + "] 的冻结窗格";
                }

                if (act == "add_comment")
                {
                    List<Excel.Range> cTargets = ResolveTargetRanges(ws, tc);
                    string note = GetStr(tc, "title");
                    if (string.IsNullOrEmpty(note)) note = GetStr(tc, "value");
                    if (cTargets.Count > 0 && !string.IsNullOrEmpty(note))
                    {
                        Excel.Range topC = (Excel.Range)cTargets[0].Cells[1, 1];
                        AiOfficeAndCrossSheetEngine.AttachHoverLogicComment(topC, note);
                        return string.Format("已在 [{0}!{1}] 添加批注：{2}",
                            ws.Name, topC.Address[false, false, Excel.XlReferenceStyle.xlA1, Type.Missing, Type.Missing], note);
                    }
                }

                if (act == "insert_chart")
                {
                    return InsertCustomChartOnSheet(ws, tc);
                }
            }

            // --- 9..17. MySQL & DataPrism Specialized Tools ---
            if (tool == "mysql_inspect")
            {
                string sql = GetStr(tc, "sql");
                string db = GetStr(tc, "database");
                RecordCapturedSql(sql, string.IsNullOrEmpty(db) ? cfg.MysqlDatabase : db);
                MysqlTableResult mr = ExecuteMysqlQuery(cfg, db, sql);
                if (!mr.Ok) return "MySQL 查询失败: " + mr.ErrorMessage;
                StringBuilder sb = new StringBuilder();
                sb.AppendLine(string.Join("\t", mr.Columns.ToArray()));
                for (int r = 0; r < Math.Min(mr.Rows.Count, 30); r++)
                {
                    sb.AppendLine(string.Join("\t", mr.Rows[r]));
                }
                inspectRowsText = sb.ToString();
                return string.Format("MySQL 实时探查 [{0}] 返回 {1} 行记录", sql, mr.Rows.Count);
            }

            if (tool == "mysql_query_to_sheet")
            {
                string sql = GetStr(tc, "sql");
                string db = GetStr(tc, "database");
                RecordCapturedSql(sql, string.IsNullOrEmpty(db) ? cfg.MysqlDatabase : db);
                string sName = GetStr(tc, "sheet_name");
                if (string.IsNullOrEmpty(sName)) sName = "MySQL智能查询";
                bool makeChart = GetBool(tc, "create_chart");
                bool asOlap = GetBool(tc, "as_olap_pivot");

                MysqlTableResult mr = ExecuteMysqlQuery(cfg, db, sql);
                if (!mr.Ok) return "MySQL 查询未成功: " + mr.ErrorMessage;
                if (mr.Columns.Count == 0) return "MySQL 语句已执行（无返回结果集）。";

                Excel.Worksheet ws = AiOfficeAndCrossSheetEngine.FindOrCreateSheet(wb, sName);
                int totalR = 1 + mr.Rows.Count;
                int totalC = mr.Columns.Count;
                object[,] mat = new object[totalR, totalC];

                for (int c = 0; c < totalC; c++) mat[0, c] = mr.Columns[c];
                for (int r = 0; r < mr.Rows.Count; r++)
                {
                    string[] rowArr = mr.Rows[r];
                    for (int c = 0; c < totalC && c < rowArr.Length; c++)
                    {
                        string cellStr = rowArr[c] ?? "";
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
                            mat[r + 1, c] = cellStr == "NULL" ? "" : cellStr;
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

                for (int c = 0; c < Math.Min(totalC, 25); c++)
                {
                    AiOfficeAndCrossSheetEngine.AttachHoverLogicComment(
                        (Excel.Range)ws.Cells[1, c + 1],
                        string.Format("【字段】{0} (Gemini AI Agent 实时 MySQL 查询列)\r\n【数据库】{1}\r\n【执行SQL】\r\n{2}",
                            mr.Columns[c], string.IsNullOrEmpty(db) ? cfg.MysqlDatabase : db, sql)
                    );
                }
                ws.Columns.AutoFit();
                ((Excel._Worksheet)ws).Activate();
                if (controller != null) controller.ShowAndSyncTaskPaneForAnalysis();

                StringBuilder previewSb = new StringBuilder();
                previewSb.AppendLine(string.Join("\t", mr.Columns.ToArray()));
                for (int r = 0; r < Math.Min(mr.Rows.Count, 15); r++) previewSb.AppendLine(string.Join("\t", mr.Rows[r]));
                inspectRowsText = previewSb.ToString();

                string extra = "";
                if (makeChart && mr.Rows.Count > 0 && totalC >= 2)
                {
                    AiOfficeAndCrossSheetEngine.InsertSmartChartOnActiveSheet(ws);
                    extra += " + 已嵌入原生对比柱状图";
                }
                if (asOlap && mr.Rows.Count > 0 && controller != null)
                {
                    controller.ActionOpenLocalGovernanceWizard();
                    extra += " + 已自动构建多维交叉透视表";
                }
                return string.Format("已执行 MySQL 查询并将 {0} 行 × {1} 列写入工作表 [{2}]{3} (SQL: {4})",
                    mr.Rows.Count, totalC, ws.Name, extra, sql);
            }

            if (tool == "excel_export_to_mysql")
            {
                if (!cfg.AllowMysqlWrite)
                {
                    return "已拦截写入：请先在【API连接设置】勾选「允许 AI Agent 执行 MySQL 写操作」后再导出到数据库。";
                }
                Excel.Worksheet srcWs = ResolveWorksheet(app, wb, GetStr(tc, "sheet_name"), false);
                SheetSchemaInfo sc = AiOfficeAndCrossSheetEngine.InspectSheetSchema(srcWs);
                if (sc == null || sc.Columns.Count == 0) return "源工作表为空，无法导出至 MySQL。";

                string tbl = Regex.Replace(GetStr(tc, "table_name"), @"[^A-Za-z0-9_]", "");
                if (string.IsNullOrEmpty(tbl)) tbl = "excel_sync_" + DateTime.Now.ToString("MMdd_HHmm");
                string db = GetStr(tc, "database");
                bool overwrite = GetBool(tc, "overwrite");
                string targetDb = string.IsNullOrEmpty(db) ? (cfg.MysqlDatabase ?? "") : db;

                MysqlTableResult existsRes = ExecuteMysqlQuery(cfg, targetDb,
                    string.Format("SELECT COUNT(*) FROM INFORMATION_SCHEMA.TABLES WHERE TABLE_SCHEMA = DATABASE() AND TABLE_NAME = '{0}';", tbl));
                bool tableExists = existsRes.Ok && existsRes.Rows.Count > 0 && OlapAndPlanningEngine.ToDouble(existsRes.Rows[0][0]) > 0;
                if (tableExists && !overwrite)
                {
                    return string.Format("⚠ 目标 MySQL 表 `{0}` 已存在。为防止误删生产数据，默认拒绝覆盖；如需原子替换请传 overwrite=true 或更换表名。", tbl);
                }

                List<string> colDefs = new List<string>();
                List<string> colIdents = new List<string>();
                for (int c = 0; c < sc.Columns.Count; c++)
                {
                    string cleanHdr = Regex.Replace(sc.Columns[c].HeaderName ?? "", @"[^\u4e00-\u9fa5A-Za-z0-9_]", "");
                    if (string.IsNullOrEmpty(cleanHdr)) cleanHdr = "col";
                    string safeCol = "c" + (c + 1) + "_" + cleanHdr;
                    colIdents.Add("`" + safeCol + "`");
                    colDefs.Add("`" + safeCol + "` " + (sc.Columns[c].IsMostlyNumeric ? "DOUBLE" : "VARCHAR(255)"));
                }

                string stageTbl = "_dp_stage_" + tbl + "_" + DateTime.Now.ToString("HHmmss");
                if (stageTbl.Length > 60) stageTbl = stageTbl.Substring(0, 60);

                MysqlTableResult crRes = ExecuteMysqlQuery(cfg, db,
                    string.Format("DROP TABLE IF EXISTS `{0}`; CREATE TABLE `{0}` ({1}) DEFAULT CHARSET=utf8mb4;", stageTbl, string.Join(", ", colDefs.ToArray())));
                if (!crRes.Ok) return "创建临时暂存表失败（原表未受影响）：" + crRes.ErrorMessage;

                int totalExportRows = Math.Max(0, sc.DataEndRow - sc.DataStartRow + 1);
                int maxAllowed = Math.Min(totalExportRows, 50000);
                int inserted = 0;
                int chunkSize = 200;
                string colHeaderCsv = string.Join(",", colIdents.ToArray());

                for (int offset = 0; offset < maxAllowed; offset += chunkSize)
                {
                    int chunkEnd = Math.Min(maxAllowed, offset + chunkSize);
                    List<string> valueTuples = new List<string>(chunkEnd - offset);
                    for (int idx = offset; idx < chunkEnd; idx++)
                    {
                        int r = sc.DataStartRow + idx;
                        List<string> vals = new List<string>(sc.Columns.Count);
                        for (int c = 0; c < sc.Columns.Count; c++)
                        {
                            object v = ((Excel.Range)srcWs.Cells[r, sc.Columns[c].ColIndex]).Value2;
                            if (v == null || Convert.ToString(v).Trim().Length == 0)
                            {
                                vals.Add("NULL");
                            }
                            else if (sc.Columns[c].IsMostlyNumeric)
                            {
                                vals.Add(OlapAndPlanningEngine.ToDouble(v).ToString(CultureInfo.InvariantCulture));
                            }
                            else
                            {
                                vals.Add("'" + Convert.ToString(v).Replace("\\", "\\\\").Replace("'", "''") + "'");
                            }
                        }
                        valueTuples.Add("(" + string.Join(",", vals.ToArray()) + ")");
                    }
                    string insSql = string.Format("INSERT INTO `{0}` ({1}) VALUES {2};", stageTbl, colHeaderCsv, string.Join(", ", valueTuples.ToArray()));
                    MysqlTableResult ir = ExecuteMysqlQuery(cfg, db, insSql);
                    if (!ir.Ok)
                    {
                        ExecuteMysqlQuery(cfg, db, string.Format("DROP TABLE IF EXISTS `{0}`;", stageTbl));
                        return string.Format("分批写入 MySQL 失败（已回滚暂存表，原 `{0}` 未被破坏）：{1}", tbl, ir.ErrorMessage);
                    }
                    inserted += valueTuples.Count;
                }

                string swapSql = tableExists
                    ? string.Format("DROP TABLE IF EXISTS `{0}_bak`; RENAME TABLE `{0}` TO `{0}_bak`, `{1}` TO `{0}`; DROP TABLE IF EXISTS `{0}_bak`;", tbl, stageTbl)
                    : string.Format("RENAME TABLE `{0}` TO `{1}`;", stageTbl, tbl);
                MysqlTableResult swapRes = ExecuteMysqlQuery(cfg, db, swapSql);
                if (!swapRes.Ok)
                {
                    ExecuteMysqlQuery(cfg, db, string.Format("DROP TABLE IF EXISTS `{0}`;", stageTbl));
                    return "原子切换目标表失败：" + swapRes.ErrorMessage;
                }
                string capWarn = totalExportRows > 50000 ? "（源表超 5 万行，已导出前 50,000 行）" : "";
                return string.Format("已安全原子写入 MySQL 表 `{0}` 共 {1} 行数据（全量暂存校验后切换）{2}！", tbl, inserted, capWarn);
            }

            if (tool == "excel_cross_lookup")
            {
                Excel.Worksheet tWs = ResolveWorksheet(app, wb, GetStr(tc, "target_sheet"), false);
                Excel.Worksheet sWs = ResolveWorksheet(app, wb, GetStr(tc, "source_sheet"), false);
                return controller.ExecuteCrossSheetLookup(
                    tWs != null ? tWs.Name : GetStr(tc, "target_sheet"),
                    GetStr(tc, "target_key"),
                    sWs != null ? sWs.Name : GetStr(tc, "source_sheet"),
                    GetStr(tc, "source_key"),
                    GetStr(tc, "return_cols"),
                    true
                );
            }

            if (tool == "excel_merge_sheets")
            {
                return controller.ConsolidateMultipleSheets(
                    GetStr(tc, "sheets_csv"),
                    GetStr(tc, "sheet_name"),
                    GetBool(tc, "as_olap_pivot")
                );
            }

            if (tool == "excel_reconcile_sheets")
            {
                Excel.Worksheet wsA = ResolveWorksheet(app, wb, GetStr(tc, "target_sheet"), false);
                Excel.Worksheet wsB = ResolveWorksheet(app, wb, GetStr(tc, "source_sheet"), false);
                return controller.ReconcileTwoSheets(
                    wsA != null ? wsA.Name : GetStr(tc, "target_sheet"),
                    wsB != null ? wsB.Name : GetStr(tc, "source_sheet"),
                    GetStr(tc, "target_key"),
                    GetStr(tc, "column")
                );
            }

            if (tool == "excel_clean_or_outliers")
            {
                Excel.Worksheet ws = ResolveWorksheet(app, wb, GetStr(tc, "sheet_name"), false);
                if (ws != null) ((Excel._Worksheet)ws).Activate();
                string m = GetStr(tc, "mode").ToLowerInvariant();
                if (m == "fix_errors") return controller.DiagnoseAndFixSheetFormulaErrors(true);
                if (m == "outliers") return AiOfficeAndCrossSheetEngine.DetectAndHighlightOutliersOnActiveSheet(ws);
                return AiOfficeAndCrossSheetEngine.OneClickSmartCleanActiveSheet(ws);
            }

            if (tool == "excel_chart_or_insight")
            {
                Excel.Worksheet ws = ResolveWorksheet(app, wb, GetStr(tc, "sheet_name"), false);
                if (ws != null) ((Excel._Worksheet)ws).Activate();
                return GetStr(tc, "mode").ToLowerInvariant() == "chart"
                    ? AiOfficeAndCrossSheetEngine.InsertSmartChartOnActiveSheet(ws)
                    : controller.GenerateAiExecutiveInsightDashboard();
            }

            if (tool == "excel_olap_action")
            {
                Excel.Worksheet ws = ResolveWorksheet(app, wb, GetStr(tc, "sheet_name"), false);
                if (ws != null) ((Excel._Worksheet)ws).Activate();
                string m = GetStr(tc, "mode").ToLowerInvariant();
                if (m == "govern_current_sheet") { controller.ActionOpenLocalGovernanceWizard(); return "已将工作表治理并构建多维动态透视表"; }
                if (m == "insert_builtin") return "已载入内置多维预算模型至 " + controller.InsertBuiltinSalesBudgetReport();
                if (m == "swap_axes") return "交换行列: " + controller.SwapAxesActiveReport();
                if (m == "expand_hierarchy") return "展开下级维度: " + controller.ExpandHierarchyActiveReport();
                if (m == "collapse_hierarchy") return "折叠末级维度: " + controller.CollapseHierarchyActiveReport();
                if (m == "top5") return controller.ApplyConditionTopN(5, false);
                if (m == "bottom5") return controller.ApplyConditionTopN(5, true);
                if (m == "zero_suppress") return controller.SetZeroSuppression("ROWS_AND_COLS");
                if (m == "reset_initial") return controller.BackToInitialState();
                if (m == "undo") return controller.UndoActiveReport();
                if (m == "redo") return controller.RedoActiveReport();
            }

            return "已完成指令处理。";
        }

        private static void WriteSmartScalarToCell(Excel.Range cell, object raw)
        {
            if (cell == null) return;
            if (raw == null) { cell.Value2 = ""; return; }
            string s = Convert.ToString(raw);
            if (s.StartsWith("="))
            {
                cell.Formula = s;
                return;
            }
            double d;
            bool isLongDigits = s.Length >= 12 && Regex.IsMatch(s, @"^\d+$");
            if (!isLongDigits && double.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, out d))
            {
                cell.Value2 = d;
            }
            else
            {
                if (isLongDigits) cell.NumberFormat = "@";
                cell.Value2 = s;
            }
        }

        private static void WriteSmartScalarToRange(Excel.Range rng, object raw)
        {
            if (rng == null) return;
            if (raw == null) { rng.Value2 = ""; return; }
            string s = Convert.ToString(raw);
            if (s.StartsWith("="))
            {
                if (rng.Rows.Count > 1 && rng.Columns.Count == 1)
                {
                    Excel.Range topC = (Excel.Range)rng.Cells[1, 1];
                    topC.Formula = s;
                    topC.AutoFill(rng, Excel.XlAutoFillType.xlFillDefault);
                }
                else
                {
                    rng.Formula = s;
                }
                return;
            }
            double d;
            bool isLongDigits = s.Length >= 12 && Regex.IsMatch(s, @"^\d+$");
            if (!isLongDigits && double.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, out d))
            {
                rng.Value2 = d;
            }
            else
            {
                if (isLongDigits) rng.NumberFormat = "@";
                rng.Value2 = s;
            }
        }

        private static string BuildAutoFilterCriteria(string op, string crit)
        {
            string c = (crit ?? "").Trim();
            string o = (op ?? "=").Trim().ToLowerInvariant();
            if (c.StartsWith(">") || c.StartsWith("<") || c.StartsWith("=")) return c;
            if (o == ">" || o == ">=" || o == "<" || o == "<=") return o + c;
            if (o == "!=" || o == "<>") return "<>" + c;
            if (o == "contains" || o == "包含") return "*" + c + "*";
            if (o == "not_contains" || o == "不包含") return "<>*" + c + "*";
            return c;
        }

        private static HashSet<int> EvaluateMatchingRows(Excel.Worksheet ws, int startR, int endR, int colIdx, string op, string crit)
        {
            HashSet<int> res = new HashSet<int>();
            if (endR < startR) return res;

            if (op == "top_n" || op == "bottom_n")
            {
                int n = 3;
                int.TryParse(crit, out n);
                n = Math.Max(1, n);
                List<KeyValuePair<int, double>> pairs = new List<KeyValuePair<int, double>>();
                for (int r = startR; r <= endR; r++)
                {
                    double dv;
                    if (double.TryParse(Convert.ToString(((Excel.Range)ws.Cells[r, colIdx]).Value2 ?? ""), NumberStyles.Any, CultureInfo.InvariantCulture, out dv))
                        pairs.Add(new KeyValuePair<int, double>(r, dv));
                }
                pairs.Sort(delegate(KeyValuePair<int, double> a, KeyValuePair<int, double> b)
                {
                    return op == "top_n" ? b.Value.CompareTo(a.Value) : a.Value.CompareTo(b.Value);
                });
                for (int i = 0; i < Math.Min(n, pairs.Count); i++) res.Add(pairs[i].Key);
                return res;
            }

            if (op == "duplicate")
            {
                Dictionary<string, List<int>> counts = new Dictionary<string, List<int>>(StringComparer.OrdinalIgnoreCase);
                for (int r = startR; r <= endR; r++)
                {
                    string v = Convert.ToString(((Excel.Range)ws.Cells[r, colIdx]).Value2 ?? "").Trim();
                    if (v.Length == 0) continue;
                    List<int> rows;
                    if (!counts.TryGetValue(v, out rows)) { rows = new List<int>(); counts[v] = rows; }
                    rows.Add(r);
                }
                foreach (KeyValuePair<string, List<int>> kv in counts)
                {
                    if (kv.Value.Count > 1)
                    {
                        for (int i = 0; i < kv.Value.Count; i++) res.Add(kv.Value[i]);
                    }
                }
                return res;
            }

            double critNum;
            bool critIsNum = double.TryParse(crit ?? "", NumberStyles.Any, CultureInfo.InvariantCulture, out critNum);

            for (int r = startR; r <= endR; r++)
            {
                string cellStr = Convert.ToString(((Excel.Range)ws.Cells[r, colIdx]).Value2 ?? "").Trim();
                if (op == "blank" || op == "empty")
                {
                    if (cellStr.Length == 0) res.Add(r);
                    continue;
                }
                double cellNum;
                bool cellIsNum = double.TryParse(cellStr, NumberStyles.Any, CultureInfo.InvariantCulture, out cellNum);

                bool match = false;
                if (critIsNum && cellIsNum && (op == ">" || op == ">=" || op == "<" || op == "<=" || op == "=" || op == "==" || op == "!=" || op == "<>"))
                {
                    if (op == ">") match = cellNum > critNum;
                    else if (op == ">=") match = cellNum >= critNum;
                    else if (op == "<") match = cellNum < critNum;
                    else if (op == "<=") match = cellNum <= critNum;
                    else if (op == "=" || op == "==") match = Math.Abs(cellNum - critNum) < 0.00001;
                    else match = Math.Abs(cellNum - critNum) >= 0.00001;
                }
                else
                {
                    if (op == "contains" || op == "包含") match = cellStr.IndexOf(crit ?? "", StringComparison.OrdinalIgnoreCase) >= 0;
                    else if (op == "not_contains" || op == "不包含") match = cellStr.IndexOf(crit ?? "", StringComparison.OrdinalIgnoreCase) < 0;
                    else if (op == "!=" || op == "<>") match = !string.Equals(cellStr, crit ?? "", StringComparison.OrdinalIgnoreCase);
                    else match = string.Equals(cellStr, crit ?? "", StringComparison.OrdinalIgnoreCase);
                }
                if (match) res.Add(r);
            }
            return res;
        }

        private static string InsertCustomChartOnSheet(Excel.Worksheet ws, Dictionary<string, object> tc)
        {
            if (ws == null) return "未找到目标工作表。";
            ((Excel._Worksheet)ws).Activate();
            SheetSchemaInfo sc = AiOfficeAndCrossSheetEngine.InspectSheetSchema(ws);
            string cTypeStr = GetStr(tc, "chart_type").ToLowerInvariant();
            Excel.XlChartType xlType = Excel.XlChartType.xlColumnClustered;
            if (cTypeStr == "bar" || cTypeStr == "条形图") xlType = Excel.XlChartType.xlBarClustered;
            else if (cTypeStr == "line" || cTypeStr == "折线图") xlType = Excel.XlChartType.xlLineMarkers;
            else if (cTypeStr == "pie" || cTypeStr == "饼图") xlType = Excel.XlChartType.xlPie;
            else if (cTypeStr == "area" || cTypeStr == "面积图") xlType = Excel.XlChartType.xlArea;
            else if (cTypeStr == "doughnut" || cTypeStr == "环形图") xlType = Excel.XlChartType.xlDoughnut;

            if (sc == null || sc.Columns.Count < 2)
            {
                return AiOfficeAndCrossSheetEngine.InsertSmartChartOnActiveSheet(ws);
            }

            int catCol = ResolveColumnIndex(ws, sc, GetStr(tc, "category_col"));
            if (catCol <= 0)
            {
                catCol = sc.Columns[0].ColIndex;
                for (int i = 0; i < sc.Columns.Count; i++)
                {
                    if (!sc.Columns[i].IsMostlyNumeric) { catCol = sc.Columns[i].ColIndex; break; }
                }
            }

            List<int> valCols = new List<int>();
            string vSpec = GetStr(tc, "value_cols");
            if (!string.IsNullOrEmpty(vSpec))
            {
                string[] parts = vSpec.Split(new char[] { ',', '，', ';' }, StringSplitOptions.RemoveEmptyEntries);
                for (int i = 0; i < parts.Length; i++)
                {
                    int vc = ResolveColumnIndex(ws, sc, parts[i].Trim());
                    if (vc > 0) valCols.Add(vc);
                }
            }
            if (valCols.Count == 0)
            {
                for (int i = 0; i < sc.Columns.Count && valCols.Count < 2; i++)
                {
                    if (sc.Columns[i].IsMostlyNumeric && sc.Columns[i].ColIndex != catCol)
                        valCols.Add(sc.Columns[i].ColIndex);
                }
            }
            if (valCols.Count == 0) return AiOfficeAndCrossSheetEngine.InsertSmartChartOnActiveSheet(ws);

            int lr, lc;
            GetEffectiveSheetBounds(ws, out lr, out lc);
            Excel.Range anchor = (Excel.Range)ws.Cells[2, lc + 2];
            Excel.ChartObjects chartObjs = (Excel.ChartObjects)ws.ChartObjects(Type.Missing);
            Excel.ChartObject co = chartObjs.Add(Convert.ToDouble(anchor.Left), Convert.ToDouble(anchor.Top) + chartObjs.Count * 20, 480, 290);
            Excel.Chart chart = co.Chart;
            chart.ChartType = xlType;

            int endR = Math.Min(sc.DataEndRow, sc.DataStartRow + 30);
            string catLet = ExcelSheetRenderer.ColIndexToLetters(catCol);
            Excel.Range xValues = ws.Range[catLet + sc.DataStartRow, catLet + endR];

            Excel.SeriesCollection scoll = (Excel.SeriesCollection)chart.SeriesCollection(Type.Missing);
            while (scoll.Count > 0) { try { scoll.Item(1).Delete(); } catch { break; } }

            for (int i = 0; i < valCols.Count; i++)
            {
                string vLet = ExcelSheetRenderer.ColIndexToLetters(valCols[i]);
                Excel.Series s = scoll.NewSeries();
                s.Name = Convert.ToString(((Excel.Range)ws.Cells[sc.HeaderRow, valCols[i]]).Value2 ?? ("系列" + (i + 1)));
                s.XValues = xValues;
                s.Values = ws.Range[vLet + sc.DataStartRow, vLet + endR];
            }

            chart.HasTitle = true;
            string title = GetStr(tc, "title");
            chart.ChartTitle.Text = !string.IsNullOrEmpty(title) ? title : (ws.Name + " · 数据可视化图表");
            return string.Format("已在 [{0}] 插入原生 {1} 图表（标题：{2}）", ws.Name, cTypeStr.Length > 0 ? cTypeStr : "column", chart.ChartTitle.Text);
        }

        private static Dictionary<string, object> TryParseAgentJson(string raw)
        {
            if (string.IsNullOrEmpty(raw)) return null;
            string s = raw.Trim();
            if (s.StartsWith("```"))
            {
                int firstNl = s.IndexOf('\n');
                if (firstNl > 0) s = s.Substring(firstNl + 1);
                if (s.EndsWith("```")) s = s.Substring(0, s.Length - 3);
                s = s.Trim();
            }
            int lBrace = s.IndexOf('{');
            int rBrace = s.LastIndexOf('}');
            if (lBrace >= 0 && rBrace > lBrace)
            {
                s = s.Substring(lBrace, rBrace - lBrace + 1);
            }
            try
            {
                JavaScriptSerializer js = new JavaScriptSerializer();
                js.MaxJsonLength = 16 * 1024 * 1024;
                return js.Deserialize<Dictionary<string, object>>(s);
            }
            catch { return null; }
        }

        private static string GetStr(Dictionary<string, object> d, string k)
        {
            return d != null && d.ContainsKey(k) && d[k] != null ? Convert.ToString(d[k]).Trim() : "";
        }

        private static bool GetBool(Dictionary<string, object> d, string k)
        {
            if (d == null || !d.ContainsKey(k) || d[k] == null) return false;
            bool b;
            if (bool.TryParse(Convert.ToString(d[k]), out b)) return b;
            return false;
        }

        private static bool TryGetNullableBool(Dictionary<string, object> d, string k, out bool val)
        {
            val = false;
            if (d == null || !d.ContainsKey(k) || d[k] == null) return false;
            string s = Convert.ToString(d[k]).Trim();
            if (s.Length == 0 || string.Equals(s, "null", StringComparison.OrdinalIgnoreCase)) return false;
            return bool.TryParse(s, out val);
        }

        private static int GetInt(Dictionary<string, object> d, string k, int defVal)
        {
            if (d == null || !d.ContainsKey(k) || d[k] == null) return defVal;
            int v;
            if (int.TryParse(Convert.ToString(d[k]).Trim(), out v)) return v;
            return defVal;
        }

        private static double GetDouble(Dictionary<string, object> d, string k, double defVal)
        {
            if (d == null || !d.ContainsKey(k) || d[k] == null) return defVal;
            double v;
            if (double.TryParse(Convert.ToString(d[k]).Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, out v)) return v;
            return defVal;
        }

        #endregion

        #region 4. Comprehensive API & MySQL Connection Settings Dialog + Interactive AI Agent Window

        public static void ShowApiAndMysqlSettingsDialog()
        {
            AiLlmConfig cfg = AiOfficeAndCrossSheetEngine.LoadLlmConfig();
            Form dlg = new Form
            {
                Text = "大岩AI · 大模型 API 与数据库智能体连接设置",
                Width = 640,
                Height = 665,
                StartPosition = FormStartPosition.CenterScreen,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                MaximizeBox = false,
                MinimizeBox = false,
                Font = new Font("Microsoft YaHei UI", 9f),
                BackColor = Color.FromArgb(248, 250, 252)
            };

            CheckBox chkEn = new CheckBox
            {
                Text = "启用在线大模型 AI Agent（勾选后由 Gemini / 云端模型实时规划并操作 Excel 与 MySQL）",
                Left = 18, Top = 12, Width = 590,
                Checked = cfg.Enabled,
                Font = new Font("Microsoft YaHei UI", 9f, FontStyle.Bold),
                ForeColor = Color.FromArgb(24, 90, 189)
            };

            // Group 1: Auth & Protocol
            GroupBox g1 = new GroupBox { Text = "1. 服务商协议、API 秘钥与云项目参数（除 Key 外的核心握手条件）", Left = 16, Top = 38, Width = 592, Height = 178, BackColor = Color.White };

            Label lProto = new Label { Text = "协议类型：", Left = 14, Top = 26, Width = 72 };
            ComboBox cboProto = new ComboBox { Left = 88, Top = 23, Width = 265, DropDownStyle = ComboBoxStyle.DropDownList };
            cboProto.Items.AddRange(new object[]
            {
                "Google Gemini 原生协议 (支持 AQ.* 与 AIza*)",
                "Google Vertex AI 协议 (绑定云项目/区域)",
                "OpenAI 兼容协议 (DeepSeek / 通义千问 / OpenAI)"
            });
            cboProto.SelectedIndex = cfg.ProviderType == "GEMINI_VERTEX" ? 1 : (cfg.ProviderType == "OPENAI_COMPAT" ? 2 : 0);

            Label lAuthHdr = new Label { Text = "鉴权传递：", Left = 365, Top = 26, Width = 68 };
            ComboBox cboAuth = new ComboBox { Left = 434, Top = 23, Width = 144, DropDownStyle = ComboBoxStyle.DropDownList };
            cboAuth.Items.AddRange(new object[] { "x-goog-api-key 头", "URL ?key= 参数", "Bearer Token 头" });
            cboAuth.SelectedIndex = cfg.AuthSendMode == "QUERY_PARAM" ? 1 : (cfg.AuthSendMode == "BEARER" ? 2 : 0);

            Label lKey = new Label { Text = "API Key：", Left = 14, Top = 60, Width = 72 };
            TextBox txtKey = new TextBox { Left = 88, Top = 57, Width = 415, PasswordChar = '●', Text = cfg.ApiKey };
            Button btnShowKey = new Button { Text = "显示", Left = 510, Top = 56, Width = 68, Height = 25 };
            btnShowKey.Click += delegate
            {
                bool hidden = txtKey.PasswordChar != '\0';
                txtKey.PasswordChar = hidden ? '\0' : '●';
                btnShowKey.Text = hidden ? "隐藏" : "显示";
            };

            Label lUrl = new Label { Text = "接入端点：", Left = 14, Top = 94, Width = 72 };
            TextBox txtUrl = new TextBox { Left = 88, Top = 91, Width = 490, Text = cfg.ApiEndpoint };

            Label lProj = new Label { Text = "项目标识：", Left = 14, Top = 128, Width = 72 };
            TextBox txtProjId = new TextBox { Left = 88, Top = 125, Width = 175, Text = cfg.GcpProjectId };
            Label lProjNum = new Label { Text = "Project#：", Left = 272, Top = 128, Width = 65 };
            TextBox txtProjNum = new TextBox { Left = 338, Top = 125, Width = 115, Text = cfg.GcpProjectNumber };
            Label lLoc = new Label { Text = "区域：", Left = 460, Top = 128, Width = 42 };
            TextBox txtLoc = new TextBox { Left = 502, Top = 125, Width = 76, Text = cfg.GcpLocation };

            cboProto.SelectedIndexChanged += delegate
            {
                if (cboProto.SelectedIndex == 0)
                {
                    if (txtUrl.Text.IndexOf("deepseek") >= 0 || txtUrl.Text.IndexOf("aiplatform") >= 0)
                        txtUrl.Text = "https://generativelanguage.googleapis.com/v1beta";
                    cboAuth.SelectedIndex = 0;
                }
                else if (cboProto.SelectedIndex == 1)
                {
                    txtUrl.Text = "https://aiplatform.googleapis.com/v1beta1";
                    cboAuth.SelectedIndex = 1;
                }
                else
                {
                    if (txtUrl.Text.IndexOf("googleapis") >= 0)
                        txtUrl.Text = "https://api.deepseek.com/v1";
                    cboAuth.SelectedIndex = 2;
                }
            };
            g1.Controls.AddRange(new Control[] { lProto, cboProto, lAuthHdr, cboAuth, lKey, txtKey, btnShowKey, lUrl, txtUrl, lProj, txtProjId, lProjNum, txtProjNum, lLoc, txtLoc });

            // Group 2: Model & Generation Params
            GroupBox g2 = new GroupBox { Text = "2. 模型选择、推理温度与繁忙自动容灾", Left = 16, Top = 224, Width = 592, Height = 102, BackColor = Color.White };
            Label lMdl = new Label { Text = "模型名称：", Left = 14, Top = 28, Width = 72 };
            ComboBox cboModel = new ComboBox { Left = 88, Top = 25, Width = 225, DropDownStyle = ComboBoxStyle.DropDown };
            cboModel.Items.AddRange(new object[]
            {
                "gemini-3.6-flash",
                "gemini-3.5-flash",
                "gemini-3.1-flash-lite-preview",
                "gemini-3-flash-preview",
                "gemini-3.1-pro-preview",
                "deepseek-chat",
                "gpt-4o-mini"
            });
            cboModel.Text = cfg.ModelName;

            Button btnFetchModels = new Button { Text = "↻ 拉取可用模型", Left = 320, Top = 24, Width = 112, Height = 26 };
            Label lTemp = new Label { Text = "温度：", Left = 442, Top = 28, Width = 44 };
            TextBox txtTemp = new TextBox { Left = 486, Top = 25, Width = 92, Text = cfg.Temperature.ToString("0.0", CultureInfo.InvariantCulture) };

            CheckBox chkFailover = new CheckBox
            {
                Text = "开启高负载自动容灾（当主模型出现 503 繁忙时，自动无缝切换备用 Flash 模型保障不断连）",
                Left = 14, Top = 64, Width = 560, Checked = cfg.AutoFailoverModels
            };
            g2.Controls.AddRange(new Control[] { lMdl, cboModel, btnFetchModels, lTemp, txtTemp, chkFailover });

            // Group 3: Network & Proxy
            GroupBox g3 = new GroupBox { Text = "3. 网络代理与超时条件（跨境访问 Google API 或企业内网环境必填）", Left = 16, Top = 334, Width = 592, Height = 68, BackColor = Color.White };
            Label lPrx = new Label { Text = "代理模式：", Left = 14, Top = 28, Width = 72 };
            ComboBox cboProxy = new ComboBox { Left = 88, Top = 25, Width = 155, DropDownStyle = ComboBoxStyle.DropDownList };
            cboProxy.Items.AddRange(new object[] { "跟随系统代理 (推荐)", "强制直连 (Direct)", "自定义 HTTP 代理" });
            cboProxy.SelectedIndex = cfg.ProxyMode == "DIRECT" ? 1 : (cfg.ProxyMode == "CUSTOM" ? 2 : 0);

            Label lPrxUrl = new Label { Text = "代理地址：", Left = 252, Top = 28, Width = 68 };
            TextBox txtPrxUrl = new TextBox { Left = 320, Top = 25, Width = 150, Text = cfg.CustomProxyUrl, Enabled = (cboProxy.SelectedIndex == 2) };
            cboProxy.SelectedIndexChanged += delegate { txtPrxUrl.Enabled = (cboProxy.SelectedIndex == 2); };

            Label lTimeout = new Label { Text = "超时(秒)：", Left = 478, Top = 28, Width = 62 };
            TextBox txtTimeout = new TextBox { Left = 540, Top = 25, Width = 38, Text = cfg.TimeoutSeconds.ToString() };
            g3.Controls.AddRange(new Control[] { lPrx, cboProxy, lPrxUrl, txtPrxUrl, lTimeout, txtTimeout });

            // Group 4: MySQL Agent Connection
            GroupBox g4 = new GroupBox { Text = "4. AI Agent 关联操控的 MySQL 数据库连接参数", Left = 16, Top = 410, Width = 592, Height = 100, BackColor = Color.White };
            Label lMh = new Label { Text = "主机：", Left = 14, Top = 28, Width = 45 };
            TextBox txtMh = new TextBox { Left = 58, Top = 25, Width = 115, Text = cfg.MysqlHost };
            Label lMp = new Label { Text = "端口：", Left = 180, Top = 28, Width = 45 };
            TextBox txtMp = new TextBox { Left = 222, Top = 25, Width = 52, Text = cfg.MysqlPort.ToString() };
            Label lMdb = new Label { Text = "默认库：", Left = 282, Top = 28, Width = 56 };
            TextBox txtMdb = new TextBox { Left = 338, Top = 25, Width = 92, Text = cfg.MysqlDatabase };
            Label lMu = new Label { Text = "账号：", Left = 438, Top = 28, Width = 44 };
            TextBox txtMu = new TextBox { Left = 480, Top = 25, Width = 98, Text = cfg.MysqlUser };

            Label lMpw = new Label { Text = "密码：", Left = 14, Top = 64, Width = 45 };
            TextBox txtMpw = new TextBox { Left = 58, Top = 61, Width = 115, PasswordChar = '●', Text = cfg.MysqlPassword };
            CheckBox chkMysqlWrite = new CheckBox
            {
                Text = "允许 AI Agent 执行 MySQL 建表/写入操作（不勾选则严格锁定只读 SELECT 安全模式）",
                Left = 185, Top = 63, Width = 395, Checked = cfg.AllowMysqlWrite
            };
            g4.Controls.AddRange(new Control[] { lMh, txtMh, lMp, txtMp, lMdb, txtMdb, lMu, txtMu, lMpw, chkMysqlWrite });

            TextBox txtDiag = new TextBox
            {
                Left = 16, Top = 518, Width = 592, Height = 54,
                Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Vertical,
                BackColor = Color.FromArgb(15, 23, 42), ForeColor = Color.FromArgb(167, 243, 208),
                Font = new Font("Consolas", 8.5f),
                Text = "提示：点击下方【测试 API 连接】或【测试 MySQL】可实时检验秘钥、模型、网络与数据库状态。"
            };

            Func<AiLlmConfig> collectCfg = delegate()
            {
                int port = 3306; int.TryParse(txtMp.Text.Trim(), out port);
                int tout = 35; int.TryParse(txtTimeout.Text.Trim(), out tout);
                double temp = 0.1; double.TryParse(txtTemp.Text.Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, out temp);
                return new AiLlmConfig
                {
                    Enabled = chkEn.Checked,
                    ProviderType = cboProto.SelectedIndex == 1 ? "GEMINI_VERTEX" : (cboProto.SelectedIndex == 2 ? "OPENAI_COMPAT" : "GEMINI_NATIVE"),
                    AuthSendMode = cboAuth.SelectedIndex == 1 ? "QUERY_PARAM" : (cboAuth.SelectedIndex == 2 ? "BEARER" : "X_GOOG_API_KEY"),
                    ApiKey = txtKey.Text.Trim(),
                    ApiEndpoint = txtUrl.Text.Trim(),
                    GcpProjectId = txtProjId.Text.Trim(),
                    GcpProjectNumber = txtProjNum.Text.Trim(),
                    GcpLocation = txtLoc.Text.Trim(),
                    ModelName = cboModel.Text.Trim(),
                    AutoFailoverModels = chkFailover.Checked,
                    Temperature = temp,
                    MaxOutputTokens = 4096,
                    ProxyMode = cboProxy.SelectedIndex == 1 ? "DIRECT" : (cboProxy.SelectedIndex == 2 ? "CUSTOM" : "SYSTEM"),
                    CustomProxyUrl = txtPrxUrl.Text.Trim(),
                    TimeoutSeconds = Math.Max(8, tout),
                    MysqlHost = txtMh.Text.Trim(),
                    MysqlPort = port,
                    MysqlDatabase = txtMdb.Text.Trim(),
                    MysqlUser = txtMu.Text.Trim(),
                    MysqlPassword = txtMpw.Text,
                    AllowMysqlWrite = chkMysqlWrite.Checked
                };
            };

            btnFetchModels.Click += delegate
            {
                txtDiag.Text = "正在从 API 端点拉取当前秘钥可用模型列表...";
                Application.DoEvents();
                string msg;
                List<string> ms = FetchAvailableModels(collectCfg(), out msg);
                if (ms.Count > 0)
                {
                    cboModel.Items.Clear();
                    for (int i = 0; i < ms.Count; i++) cboModel.Items.Add(ms[i]);
                    if (ms.Contains("gemini-3.6-flash")) cboModel.SelectedItem = "gemini-3.6-flash";
                    else cboModel.SelectedIndex = 0;
                }
                txtDiag.Text = msg;
            };

            Button btnTestApi = new Button { Text = "⚡ 测试 API 连接", Left = 16, Top = 582, Width = 135, Height = 34, BackColor = Color.FromArgb(237, 233, 254), ForeColor = Color.FromArgb(91, 33, 182), FlatStyle = FlatStyle.Flat };
            btnTestApi.Click += delegate
            {
                txtDiag.Text = "正在连接大模型 API 执行握手测试，请稍候...";
                Application.DoEvents();
                txtDiag.Text = TestLlmConnection(collectCfg());
            };

            Button btnTestDb = new Button { Text = "⚡ 测试 MySQL", Left = 158, Top = 582, Width = 125, Height = 34, BackColor = Color.FromArgb(209, 250, 229), ForeColor = Color.FromArgb(6, 78, 59), FlatStyle = FlatStyle.Flat };
            btnTestDb.Click += delegate
            {
                txtDiag.Text = "正在检测 MySQL 数据库连通性...";
                Application.DoEvents();
                txtDiag.Text = TestMysqlConnection(collectCfg());
            };

            Button btnSave = new Button { Text = "保存并生效", DialogResult = DialogResult.OK, Left = 402, Top = 582, Width = 120, Height = 34, BackColor = Color.FromArgb(24, 90, 189), ForeColor = Color.White, FlatStyle = FlatStyle.Flat };
            Button btnCancel = new Button { Text = "取消", DialogResult = DialogResult.Cancel, Left = 530, Top = 582, Width = 78, Height = 34 };

            dlg.Controls.AddRange(new Control[] { chkEn, g1, g2, g3, g4, txtDiag, btnTestApi, btnTestDb, btnSave, btnCancel });
            if (dlg.ShowDialog() == DialogResult.OK)
            {
                AiOfficeAndCrossSheetEngine.SaveLlmConfig(collectCfg());
            }
        }

        public static void ShowAiAgentWorkspaceDialog(CoreEngineController controller, Excel.Application app, Dictionary<string, SheetReportBinding> bindings)
        {
            ShowAiAgentWorkspaceDialog(controller, app, bindings, 0, null);
        }

        public static void ShowAiAgentWorkspaceDialog(
            CoreEngineController controller,
            Excel.Application app,
            Dictionary<string, SheetReportBinding> bindings,
            int initialTabIndex,
            string initialSql)
        {
            if (_activeAgentWindow != null && !_activeAgentWindow.IsDisposed)
            {
                if (_activeAgentTabs != null && initialTabIndex >= 0 && initialTabIndex < _activeAgentTabs.TabCount)
                {
                    _activeAgentTabs.SelectedIndex = initialTabIndex;
                }
                if (_activeSqlDebugger != null && !string.IsNullOrEmpty(initialSql))
                {
                    _activeSqlDebugger.SetSqlAndInspect(initialSql, "", true);
                }
                _activeAgentWindow.BringToFront();
                _activeAgentWindow.Focus();
                return;
            }

            Rectangle wa = Screen.PrimaryScreen != null ? Screen.PrimaryScreen.WorkingArea : new Rectangle(0, 0, 1600, 900);
            int winW = Math.Min(1160, Math.Max(840, wa.Width - 180));
            int winH = Math.Min(780, Math.Max(600, wa.Height - 50));
            Form win = new Form
            {
                Text = "大岩AI · Gemini AI Agent 对话与 SQL 逐位置对数调试台",
                Width = winW,
                Height = winH,
                MinimumSize = new Size(780, 560),
                StartPosition = FormStartPosition.Manual,
                Left = Math.Max(wa.Left + 16, wa.Left + (wa.Width - winW) / 2),
                Top = Math.Max(wa.Top + 20, wa.Top + (wa.Height - winH) / 2),
                Font = new Font("Microsoft YaHei UI", 9f),
                BackColor = Color.FromArgb(248, 250, 252)
            };

            Panel topBar = new Panel { Dock = DockStyle.Top, Height = 42, BackColor = Color.FromArgb(30, 27, 75), Padding = new Padding(10, 6, 10, 6) };
            AiLlmConfig initCfg = AiOfficeAndCrossSheetEngine.LoadLlmConfig();
            Label lblStatus = new Label
            {
                Text = string.Format("✦ AI Agent 在线 | 模型: {0} | MySQL: {1}:{2}/{3}",
                    initCfg.ModelName, initCfg.MysqlHost, initCfg.MysqlPort, initCfg.MysqlDatabase),
                ForeColor = Color.FromArgb(196, 181, 253),
                Font = new Font("Microsoft YaHei UI", 8.8f, FontStyle.Bold),
                Dock = DockStyle.Fill,
                AutoEllipsis = true,
                TextAlign = ContentAlignment.MiddleLeft
            };

            Button btnRedo = new Button { Text = "↷ 重做", Dock = DockStyle.Right, Width = 76, FlatStyle = FlatStyle.Flat, BackColor = Color.FromArgb(238, 242, 255), ForeColor = Color.FromArgb(30, 27, 75) };
            btnRedo.Click += delegate { if (controller != null) { EnsureExcelReadyForMutation(app); controller.RedoActiveReport(); } };

            Button btnUndo = new Button { Text = "↶ 回退上一步", Dock = DockStyle.Right, Width = 108, FlatStyle = FlatStyle.Flat, BackColor = Color.White, ForeColor = Color.FromArgb(30, 27, 75) };
            btnUndo.Click += delegate { if (controller != null) { EnsureExcelReadyForMutation(app); controller.UndoActiveReport(); } };

            Button btnCfg = new Button { Text = "⚙ API与MySQL设置", Dock = DockStyle.Right, Width = 152, FlatStyle = FlatStyle.Flat, BackColor = Color.FromArgb(109, 40, 217), ForeColor = Color.White };
            btnCfg.Click += delegate
            {
                ShowApiAndMysqlSettingsDialog();
                AiLlmConfig c2 = AiOfficeAndCrossSheetEngine.LoadLlmConfig();
                lblStatus.Text = string.Format("✦ AI Agent 在线 | 模型: {0} | MySQL: {1}:{2}/{3}",
                    c2.ModelName, c2.MysqlHost, c2.MysqlPort, c2.MysqlDatabase);
            };
            Button btnShowPane = new Button { Text = "⊞ 多维面板", Dock = DockStyle.Right, Width = 92, FlatStyle = FlatStyle.Flat, BackColor = Color.FromArgb(16, 124, 65), ForeColor = Color.White };
            btnShowPane.Click += delegate { if (controller != null) controller.ShowAndSyncTaskPaneForAnalysis(); };

            topBar.Controls.Add(lblStatus);
            topBar.Controls.Add(btnShowPane);
            topBar.Controls.Add(btnRedo);
            topBar.Controls.Add(btnUndo);
            topBar.Controls.Add(btnCfg);

            TabControl mainTabs = new TabControl
            {
                Dock = DockStyle.Fill,
                Font = new Font("Microsoft YaHei UI", 9.2f, FontStyle.Bold)
            };
            _activeAgentTabs = mainTabs;

            TabPage tabAgent = new TabPage("🤖 AI 对话智能体") { BackColor = Color.FromArgb(248, 250, 252) };
            TabPage tabSqlDebug = new TabPage("🔍 SQL 逐位置对数调试台") { BackColor = Color.FromArgb(248, 250, 252) };

            // Quick Scenario Prompt Bar (Tab 1)
            Panel presetPanel = new Panel { Dock = DockStyle.Top, Height = 68, Padding = new Padding(10, 6, 10, 4), BackColor = Color.White };
            Label lPre = new Label { Text = "快捷智能体任务（点击填入指令，支持任意 Excel 格式配色/行列编辑/公式筛选图表 与 MySQL 联动）：", Dock = DockStyle.Top, Height = 20, ForeColor = Color.FromArgb(71, 85, 105), Font = new Font("Microsoft YaHei UI", 8.8f) };
            ComboBox cboPresets = new ComboBox { Dock = DockStyle.Top, DropDownStyle = ComboBoxStyle.DropDownList, Font = new Font("Microsoft YaHei UI", 9f) };
            cboPresets.Items.AddRange(new object[]
            {
                "对当前sheet第二行变成红色字体，第六行变成绿色字体，并将表头首行加粗居中",
                "把当前表金额最高的 3 整行背景标为浅绿色并加粗，再按金额列降序排列",
                "在当前表末尾新增一列计算占比百分比（保留两位小数0.00%），并在数据最底部添加一行合计行",
                "查询 MySQL 数据库 sap_ao_db 中 test1 表的全部数据写入 Sheet1，并总结数据特征",
                "用 SQL 按大区汇总 MySQL 中 sap_ao_db.test1 的金额并降序排列，写入 Excel 新表且自动插入柱状图",
                "将当前活动 Excel 工作表一键构建为数棱多维动态透视表",
                "查看当前 MySQL 里有哪些数据库、数据表和视图，并汇报各表字段结构"
            });
            presetPanel.Controls.Add(cboPresets);
            presetPanel.Controls.Add(lPre);

            // Bottom Input Panel (Tab 1)
            Panel bottomPanel = new Panel { Dock = DockStyle.Bottom, Height = 108, Padding = new Padding(10, 6, 10, 10), BackColor = Color.White };
            TextBox txtInput = new TextBox
            {
                Dock = DockStyle.Fill,
                Multiline = true,
                ScrollBars = ScrollBars.Vertical,
                Font = new Font("Microsoft YaHei UI", 9.5f),
                Text = "对当前sheet第二行变成红色字体，第六行变成绿色字体"
            };
            Panel rightActionStack = new Panel { Dock = DockStyle.Right, Width = 148, Padding = new Padding(6, 0, 0, 0) };
            Button btnSend = new Button
            {
                Text = "✦ 发送指令执行",
                Dock = DockStyle.Top,
                Height = 52,
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.FromArgb(109, 40, 217),
                ForeColor = Color.White,
                Font = new Font("Microsoft YaHei UI", 9.2f, FontStyle.Bold)
            };
            Button btnDebugSqlFromChat = new Button
            {
                Text = "◎ SQL逐位核对 >>",
                Dock = DockStyle.Bottom,
                Height = 34,
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.FromArgb(2, 132, 199),
                ForeColor = Color.White,
                Font = new Font("Microsoft YaHei UI", 8.8f, FontStyle.Bold)
            };
            rightActionStack.Controls.Add(btnSend);
            rightActionStack.Controls.Add(btnDebugSqlFromChat);
            bottomPanel.Controls.Add(txtInput);
            bottomPanel.Controls.Add(rightActionStack);

            // Center Chat History Log (Tab 1)
            TextBox txtChat = new TextBox
            {
                Dock = DockStyle.Fill,
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Vertical,
                BackColor = Color.FromArgb(15, 23, 42),
                ForeColor = Color.FromArgb(226, 232, 240),
                Font = new Font("Microsoft YaHei UI", 9.2f),
                Text = "🤖 欢迎使用【大岩AI · Gemini 全功能数据智能体】！\r\n" +
                       "• 已挂载完整 Excel 原生对象引擎：支持任意单元格/整行/整列字体颜色、底色填充、边框合并、读写数据与公式、增删行列、排序筛选、条件高亮、冻结窗格、原生图表及跨表匹配合并。\r\n" +
                       "• 已集成【🔍 SQL 逐位置对数调试台】（上方第二个标签页 / 右下角一键进入）：支持按 WITH CTE / FROM / JOIN / WHERE / GROUP BY / 计算列位置定位并实时查出截止该位置的数据用于对账。\r\n" +
                       "--------------------------------------------------------------------------------\r\n"
            };

            tabAgent.Controls.Add(txtChat);
            tabAgent.Controls.Add(presetPanel);
            tabAgent.Controls.Add(bottomPanel);

            // Tab 2: SQL Step Debugger Workbench
            SqlStepDebuggerControl sqlDebugger = new SqlStepDebuggerControl(controller, app, delegate(string msg)
            {
                if (!lblStatus.IsDisposed) lblStatus.Text = msg;
            });
            _activeSqlDebugger = sqlDebugger;
            tabSqlDebug.Controls.Add(sqlDebugger);

            mainTabs.TabPages.Add(tabAgent);
            mainTabs.TabPages.Add(tabSqlDebug);

            cboPresets.SelectedIndexChanged += delegate
            {
                if (cboPresets.SelectedItem != null) txtInput.Text = Convert.ToString(cboPresets.SelectedItem);
            };

            btnDebugSqlFromChat.Click += delegate
            {
                string rawIn = txtInput.Text.Trim();
                string sqlToLoad = "";
                string dbToLoad = "";
                string rsn;
                if (SqlCheckpointEngine.IsSafeReadOnlyQuery(rawIn, out rsn))
                {
                    sqlToLoad = rawIn;
                }
                else if (!string.IsNullOrEmpty(_lastCapturedSql))
                {
                    sqlToLoad = _lastCapturedSql;
                    dbToLoad = _lastCapturedSqlDb;
                }
                if (!string.IsNullOrEmpty(sqlToLoad))
                {
                    sqlDebugger.SetSqlAndInspect(sqlToLoad, dbToLoad, true);
                }
                mainTabs.SelectedTab = tabSqlDebug;
            };

            btnSend.Click += delegate
            {
                string q = txtInput.Text.Trim();
                if (q.Length == 0) return;
                btnSend.Enabled = false;
                btnSend.Text = "执行中...";
                txtChat.AppendText("\r\n👤 【您】： " + q + "\r\n⏳ Gemini Agent 正在思考并操控 Excel / MySQL...\r\n");
                Application.DoEvents();
                string prevSql = _lastCapturedSql;
                try
                {
                    string ans = RunAgentTurn(controller, app, bindings, q);
                    // Also capture fenced ```sql ... ``` blocks returned in text replies
                    Match mSql = Regex.Match(ans ?? "", @"```sql\s*([\s\S]*?)```", RegexOptions.IgnoreCase);
                    if (mSql.Success && !string.IsNullOrEmpty(mSql.Groups[1].Value.Trim()))
                    {
                        RecordCapturedSql(mSql.Groups[1].Value.Trim(), "");
                    }
                    txtChat.AppendText(ans + "\r\n");
                    if (!string.IsNullOrEmpty(_lastCapturedSql) && _lastCapturedSql != prevSql)
                    {
                        txtChat.AppendText("💡 已捕获本轮 SQL，可点击右下角【🔍 SQL逐位核对 >>】按计算位置逐段核对数据。\r\n");
                    }
                    txtChat.AppendText("--------------------------------------------------------------------------------\r\n");
                }
                catch (Exception ex)
                {
                    txtChat.AppendText("❌ 执行异常：" + ex.Message + "\r\n");
                }
                finally
                {
                    btnSend.Enabled = true;
                    btnSend.Text = "✦ 发送指令执行";
                }
            };

            if (!string.IsNullOrEmpty(initialSql))
            {
                sqlDebugger.SetSqlAndInspect(initialSql, "", true);
            }
            if (initialTabIndex >= 0 && initialTabIndex < mainTabs.TabCount)
            {
                mainTabs.SelectedIndex = initialTabIndex;
            }

            win.FormClosed += delegate
            {
                _activeAgentWindow = null;
                _activeAgentTabs = null;
                _activeSqlDebugger = null;
            };

            win.Shown += delegate
            {
                try
                {
                    txtChat.SelectionStart = txtChat.TextLength;
                    txtChat.SelectionLength = 0;
                    if (mainTabs.SelectedIndex == 0) txtInput.Focus();
                }
                catch { }
            };

            win.Controls.Add(mainTabs);
            win.Controls.Add(topBar);
            _activeAgentWindow = win;
            win.Show();
        }

        #endregion
    }
}
