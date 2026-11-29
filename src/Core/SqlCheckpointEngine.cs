using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace DataPrism.ExcelAddin
{
    public enum SqlTokenKind
    {
        Word,
        QuotedIdent,
        StringLit,
        Number,
        Comment,
        LParen,
        RParen,
        Comma,
        Semicolon,
        Dot,
        Star,
        Operator
    }

    public sealed class SqlToken
    {
        public SqlTokenKind Kind;
        public string Text;
        public string Upper;
        public int Start;
        public int End;
        public int Line; // 1-based
        public int Col;  // 1-based
    }

    public sealed class SqlCheckpoint
    {
        public string Id;
        public int OrderIndex;
        public int IndentLevel;
        public string Category; // CTE, FROM, JOIN, WHERE, GROUP, HAVING, SELECT_COL, UNION, ORDER, FINAL, READONLY_WARN
        public string Label;
        public int StartOffset;
        public int EndOffset;
        public int ScopeStartOffset;
        public int ScopeEndOffset;
        public int Line;
        public string CutoffSql;
        public string CountSql;
        public string FocusColumnName;
        public bool ShowInTree = true;
        public bool IsExecutable = true;
        public bool HasExplicitLimit;
    }

    public sealed class SqlAnalysisPlan
    {
        public string OriginalSql = "";
        public List<SqlCheckpoint> AllCheckpoints = new List<SqlCheckpoint>();
        public List<SqlCheckpoint> TreeCheckpoints = new List<SqlCheckpoint>();
        public List<int> LineStarts = new List<int>();
        public string ParseWarning = "";

        public int GetLineFromOffset(int offset)
        {
            if (LineStarts.Count == 0) return 1;
            int pos = Math.Max(0, Math.Min(offset, OriginalSql.Length));
            int lo = 0, hi = LineStarts.Count - 1;
            while (lo <= hi)
            {
                int mid = (lo + hi) >> 1;
                if (LineStarts[mid] <= pos) lo = mid + 1;
                else hi = mid - 1;
            }
            return Math.Max(1, hi + 1);
        }

        public void GetLineColFromOffset(int offset, out int line, out int col)
        {
            line = GetLineFromOffset(offset);
            int lineStart = (line - 1 < LineStarts.Count) ? LineStarts[line - 1] : 0;
            int clamped = Math.Max(lineStart, Math.Min(offset, OriginalSql.Length));
            col = (clamped - lineStart) + 1;
        }

        /// <summary>
        /// Resolves any cursor caret offset inside the SQL editor to the most specific cumulative checkpoint.
        /// Priority:
        /// 1. Smallest executable checkpoint enclosing caretOffset [StartOffset .. EndOffset].
        /// 2. Same-line checkpoint closest to caretOffset (e.g. clicking trailing whitespace on a line).
        /// 3. Preceding checkpoint with highest StartOffset <= caretOffset (or first checkpoint overall).
        /// </summary>
        public SqlCheckpoint FindCheckpointAtOffset(int caretOffset)
        {
            if (AllCheckpoints.Count == 0) return null;
            int pos = Math.Max(0, Math.Min(caretOffset, OriginalSql.Length));

            SqlCheckpoint bestEnclosing = null;
            int bestSpan = int.MaxValue;
            int bestOrder = -1;

            for (int i = 0; i < AllCheckpoints.Count; i++)
            {
                SqlCheckpoint cp = AllCheckpoints[i];
                if (!cp.IsExecutable) continue;
                if (pos >= cp.StartOffset && pos <= cp.EndOffset)
                {
                    int span = cp.EndOffset - cp.StartOffset;
                    // Prefer narrower span; on ties prefer higher IndentLevel or later OrderIndex
                    if (span < bestSpan || (span == bestSpan && (cp.IndentLevel > (bestEnclosing != null ? bestEnclosing.IndentLevel : -1) || cp.OrderIndex > bestOrder)))
                    {
                        bestEnclosing = cp;
                        bestSpan = span;
                        bestOrder = cp.OrderIndex;
                    }
                }
            }
            if (bestEnclosing != null) return bestEnclosing;

            // Check checkpoints on the exact same line as caret
            int caretLine = GetLineFromOffset(pos);
            SqlCheckpoint sameLineBest = null;
            int bestDist = int.MaxValue;
            for (int i = 0; i < AllCheckpoints.Count; i++)
            {
                SqlCheckpoint cp = AllCheckpoints[i];
                if (!cp.IsExecutable) continue;
                int cpEndLine = GetLineFromOffset(cp.EndOffset);
                if (caretLine >= cp.Line && caretLine <= cpEndLine)
                {
                    int dist = pos < cp.StartOffset ? (cp.StartOffset - pos) : (pos > cp.EndOffset ? (pos - cp.EndOffset) : 0);
                    if (dist < bestDist || (dist == bestDist && (cp.EndOffset - cp.StartOffset) < (sameLineBest != null ? (sameLineBest.EndOffset - sameLineBest.StartOffset) : int.MaxValue)))
                    {
                        sameLineBest = cp;
                        bestDist = dist;
                    }
                }
            }
            if (sameLineBest != null) return sameLineBest;

            // Fallback: last checkpoint starting at or before caret (in textual order), or first executable
            SqlCheckpoint preceding = null;
            for (int i = 0; i < AllCheckpoints.Count; i++)
            {
                SqlCheckpoint cp = AllCheckpoints[i];
                if (!cp.IsExecutable) continue;
                if (cp.StartOffset <= pos)
                {
                    if (preceding == null || cp.StartOffset > preceding.StartOffset ||
                        (cp.StartOffset == preceding.StartOffset && cp.OrderIndex > preceding.OrderIndex))
                    {
                        preceding = cp;
                    }
                }
            }
            if (preceding != null) return preceding;

            for (int i = 0; i < AllCheckpoints.Count; i++)
            {
                if (AllCheckpoints[i].IsExecutable) return AllCheckpoints[i];
            }
            return AllCheckpoints[0];
        }
    }

    internal sealed class SelectItemPart
    {
        public int StartTok;
        public int EndTok;
        public int StartOffset;
        public int EndOffset;
        public string RawWithAlias;
        public string DisplayName;
        public bool IsStar;
        public bool IsComputedOrAliased;
    }

    public static class SqlCheckpointEngine
    {
        private static readonly HashSet<string> ForbiddenWriteKeywords = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "INSERT", "UPDATE", "DELETE", "REPLACE", "MERGE", "DROP", "ALTER", "CREATE",
            "TRUNCATE", "RENAME", "GRANT", "REVOKE", "CALL", "EXECUTE", "PREPARE",
            "DEALLOCATE", "DO", "HANDLER", "LOCK", "UNLOCK", "ANALYZE", "OPTIMIZE"
        };

        private static readonly HashSet<string> AggregateOrWindowKeywords = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "SUM", "COUNT", "AVG", "MIN", "MAX", "GROUP_CONCAT", "JSON_ARRAYAGG", "JSON_OBJECTAGG",
            "OVER", "ROW_NUMBER", "RANK", "DENSE_RANK", "LAG", "LEAD", "FIRST_VALUE", "LAST_VALUE"
        };

        public static List<SqlToken> Tokenize(string sql, out List<int> lineStarts)
        {
            string s = sql ?? "";
            List<SqlToken> tokens = new List<SqlToken>();
            lineStarts = new List<int>();
            lineStarts.Add(0);

            int n = s.Length;
            int line = 1;
            int lineStart = 0;

            int i = 0;
            while (i < n)
            {
                char ch = s[i];

                // Track newlines carefully outside tokens too
                if (ch == '\r')
                {
                    if (i + 1 < n && s[i + 1] == '\n') i += 2;
                    else i++;
                    line++;
                    lineStart = i;
                    lineStarts.Add(lineStart);
                    continue;
                }
                if (ch == '\n')
                {
                    i++;
                    line++;
                    lineStart = i;
                    lineStarts.Add(lineStart);
                    continue;
                }
                if (char.IsWhiteSpace(ch))
                {
                    i++;
                    continue;
                }

                int tokStart = i;
                int tokLine = line;
                int tokCol = (tokStart - lineStart) + 1;

                // Line comment --
                if (ch == '-' && i + 1 < n && s[i + 1] == '-')
                {
                    i += 2;
                    while (i < n && s[i] != '\r' && s[i] != '\n') i++;
                    tokens.Add(new SqlToken { Kind = SqlTokenKind.Comment, Text = s.Substring(tokStart, i - tokStart), Upper = "", Start = tokStart, End = i, Line = tokLine, Col = tokCol });
                    continue;
                }

                // MySQL hash comment #
                if (ch == '#')
                {
                    i++;
                    while (i < n && s[i] != '\r' && s[i] != '\n') i++;
                    tokens.Add(new SqlToken { Kind = SqlTokenKind.Comment, Text = s.Substring(tokStart, i - tokStart), Upper = "", Start = tokStart, End = i, Line = tokLine, Col = tokCol });
                    continue;
                }

                // Block comment /* ... */
                if (ch == '/' && i + 1 < n && s[i + 1] == '*')
                {
                    i += 2;
                    while (i < n)
                    {
                        if (s[i] == '*' && i + 1 < n && s[i + 1] == '/') { i += 2; break; }
                        if (s[i] == '\r')
                        {
                            if (i + 1 < n && s[i + 1] == '\n') i += 2;
                            else i++;
                            line++;
                            lineStart = i;
                            lineStarts.Add(lineStart);
                            continue;
                        }
                        if (s[i] == '\n')
                        {
                            i++;
                            line++;
                            lineStart = i;
                            lineStarts.Add(lineStart);
                            continue;
                        }
                        i++;
                    }
                    tokens.Add(new SqlToken { Kind = SqlTokenKind.Comment, Text = s.Substring(tokStart, i - tokStart), Upper = "", Start = tokStart, End = i, Line = tokLine, Col = tokCol });
                    continue;
                }

                // Single-quoted string literal '...'
                if (ch == '\'')
                {
                    i++;
                    while (i < n)
                    {
                        if (s[i] == '\\' && i + 1 < n) { i += 2; continue; }
                        if (s[i] == '\'')
                        {
                            if (i + 1 < n && s[i + 1] == '\'') { i += 2; continue; }
                            i++;
                            break;
                        }
                        if (s[i] == '\r' || s[i] == '\n')
                        {
                            if (s[i] == '\r' && i + 1 < n && s[i + 1] == '\n') i += 2;
                            else i++;
                            line++;
                            lineStart = i;
                            lineStarts.Add(lineStart);
                            continue;
                        }
                        i++;
                    }
                    tokens.Add(new SqlToken { Kind = SqlTokenKind.StringLit, Text = s.Substring(tokStart, i - tokStart), Upper = "", Start = tokStart, End = i, Line = tokLine, Col = tokCol });
                    continue;
                }

                // Backtick identifier `...`
                if (ch == '`')
                {
                    i++;
                    while (i < n)
                    {
                        if (s[i] == '`')
                        {
                            if (i + 1 < n && s[i + 1] == '`') { i += 2; continue; }
                            i++;
                            break;
                        }
                        i++;
                    }
                    tokens.Add(new SqlToken { Kind = SqlTokenKind.QuotedIdent, Text = s.Substring(tokStart, i - tokStart), Upper = "", Start = tokStart, End = i, Line = tokLine, Col = tokCol });
                    continue;
                }

                // Double-quoted identifier / string "..."
                if (ch == '"')
                {
                    i++;
                    while (i < n)
                    {
                        if (s[i] == '\\' && i + 1 < n) { i += 2; continue; }
                        if (s[i] == '"')
                        {
                            if (i + 1 < n && s[i + 1] == '"') { i += 2; continue; }
                            i++;
                            break;
                        }
                        if (s[i] == '\r' || s[i] == '\n')
                        {
                            if (s[i] == '\r' && i + 1 < n && s[i + 1] == '\n') i += 2;
                            else i++;
                            line++;
                            lineStart = i;
                            lineStarts.Add(lineStart);
                            continue;
                        }
                        i++;
                    }
                    tokens.Add(new SqlToken { Kind = SqlTokenKind.QuotedIdent, Text = s.Substring(tokStart, i - tokStart), Upper = "", Start = tokStart, End = i, Line = tokLine, Col = tokCol });
                    continue;
                }

                // Bracket identifier [ident]
                if (ch == '[')
                {
                    i++;
                    while (i < n && s[i] != ']') i++;
                    if (i < n && s[i] == ']') i++;
                    tokens.Add(new SqlToken { Kind = SqlTokenKind.QuotedIdent, Text = s.Substring(tokStart, i - tokStart), Upper = "", Start = tokStart, End = i, Line = tokLine, Col = tokCol });
                    continue;
                }

                // Number
                if (char.IsDigit(ch))
                {
                    i++;
                    while (i < n && (char.IsDigit(s[i]) || s[i] == '.')) i++;
                    if (i < n && (s[i] == 'e' || s[i] == 'E'))
                    {
                        int save = i++;
                        if (i < n && (s[i] == '+' || s[i] == '-')) i++;
                        if (i < n && char.IsDigit(s[i]))
                        {
                            while (i < n && char.IsDigit(s[i])) i++;
                        }
                        else i = save;
                    }
                    tokens.Add(new SqlToken { Kind = SqlTokenKind.Number, Text = s.Substring(tokStart, i - tokStart), Upper = "", Start = tokStart, End = i, Line = tokLine, Col = tokCol });
                    continue;
                }

                // Identifier or Keyword (ASCII or Unicode e.g. Chinese table/column names)
                if (IsIdentStart(ch))
                {
                    i++;
                    while (i < n && IsIdentPart(s[i])) i++;
                    string txt = s.Substring(tokStart, i - tokStart);
                    tokens.Add(new SqlToken { Kind = SqlTokenKind.Word, Text = txt, Upper = txt.ToUpperInvariant(), Start = tokStart, End = i, Line = tokLine, Col = tokCol });
                    continue;
                }

                // Punctuation
                if (ch == '(') { i++; tokens.Add(new SqlToken { Kind = SqlTokenKind.LParen, Text = "(", Upper = "", Start = tokStart, End = i, Line = tokLine, Col = tokCol }); continue; }
                if (ch == ')') { i++; tokens.Add(new SqlToken { Kind = SqlTokenKind.RParen, Text = ")", Upper = "", Start = tokStart, End = i, Line = tokLine, Col = tokCol }); continue; }
                if (ch == ',') { i++; tokens.Add(new SqlToken { Kind = SqlTokenKind.Comma, Text = ",", Upper = "", Start = tokStart, End = i, Line = tokLine, Col = tokCol }); continue; }
                if (ch == ';') { i++; tokens.Add(new SqlToken { Kind = SqlTokenKind.Semicolon, Text = ";", Upper = "", Start = tokStart, End = i, Line = tokLine, Col = tokCol }); continue; }
                if (ch == '.') { i++; tokens.Add(new SqlToken { Kind = SqlTokenKind.Dot, Text = ".", Upper = "", Start = tokStart, End = i, Line = tokLine, Col = tokCol }); continue; }
                if (ch == '*') { i++; tokens.Add(new SqlToken { Kind = SqlTokenKind.Star, Text = "*", Upper = "", Start = tokStart, End = i, Line = tokLine, Col = tokCol }); continue; }

                // Multi-char operators
                if (i + 1 < n)
                {
                    string two = s.Substring(i, 2);
                    if (two == "<>" || two == "!=" || two == "<=" || two == ">=" || two == ":=" || two == "||" || two == "&&" || two == "->")
                    {
                        i += 2;
                        if (i < n && s[i - 1] == '>' && s[i] == '>') { i++; two = "->>"; } // MySQL JSON ->>
                        tokens.Add(new SqlToken { Kind = SqlTokenKind.Operator, Text = two, Upper = "", Start = tokStart, End = i, Line = tokLine, Col = tokCol });
                        continue;
                    }
                }

                i++;
                tokens.Add(new SqlToken { Kind = SqlTokenKind.Operator, Text = s.Substring(tokStart, 1), Upper = "", Start = tokStart, End = i, Line = tokLine, Col = tokCol });
            }

            return tokens;
        }

        private static bool IsIdentStart(char c)
        {
            return char.IsLetter(c) || c == '_' || c == '@' || c == '$' || (c >= '\u4e00' && c <= '\u9fff');
        }

        private static bool IsIdentPart(char c)
        {
            return IsIdentStart(c) || char.IsDigit(c);
        }

        public static bool IsSafeReadOnlyQuery(string sql, out string reason)
        {
            reason = "";
            List<int> dummyLines;
            List<SqlToken> all = Tokenize(sql, out dummyLines);
            List<SqlToken> code = FilterCodeTokens(all);
            if (code.Count == 0) { reason = "SQL 为空"; return false; }

            // Check no internal semicolon splitting multiple statements
            int depth = 0;
            for (int i = 0; i < code.Count; i++)
            {
                if (code[i].Kind == SqlTokenKind.LParen) depth++;
                else if (code[i].Kind == SqlTokenKind.RParen) depth = Math.Max(0, depth - 1);
                else if (code[i].Kind == SqlTokenKind.Semicolon && depth == 0)
                {
                    if (i < code.Count - 1)
                    {
                        reason = "仅允许单条只读查询语句执行，禁止多语句分号执行。";
                        return false;
                    }
                }
            }

            int start = 0;
            while (start < code.Count && code[start].Kind == SqlTokenKind.LParen) start++;
            if (start >= code.Count || code[start].Kind != SqlTokenKind.Word)
            {
                reason = "查询必须以 SELECT / WITH / EXPLAIN 开头。";
                return false;
            }
            string first = code[start].Upper;
            if (first != "SELECT" && first != "WITH" && first != "SHOW" && first != "DESCRIBE" && first != "DESC" && first != "EXPLAIN")
            {
                reason = "安全策略：仅允许 SELECT / WITH / SHOW / DESC / EXPLAIN 只读查询。";
                return false;
            }

            for (int i = 0; i < code.Count; i++)
            {
                if (code[i].Kind != SqlTokenKind.Word) continue;
                string u = code[i].Upper;
                if (ForbiddenWriteKeywords.Contains(u))
                {
                    reason = "检测到写操作或管理关键字 [" + code[i].Text + "]，已拦截。";
                    return false;
                }
                if (u == "INTO" && i + 1 < code.Count && (code[i + 1].Upper == "OUTFILE" || code[i + 1].Upper == "DUMPFILE"))
                {
                    reason = "禁止 INTO OUTFILE / DUMPFILE。";
                    return false;
                }
                if (u == "FOR" && i + 1 < code.Count && code[i + 1].Upper == "UPDATE")
                {
                    reason = "禁止 FOR UPDATE 加锁查询。";
                    return false;
                }
            }
            return true;
        }

        private static List<SqlToken> FilterCodeTokens(List<SqlToken> all)
        {
            List<SqlToken> code = new List<SqlToken>(all.Count);
            for (int i = 0; i < all.Count; i++)
            {
                if (all[i].Kind != SqlTokenKind.Comment) code.Add(all[i]);
            }
            return code;
        }

        public static string ApplyPreviewLimit(string sql, int maxRows, out bool truncatedByLimit)
        {
            truncatedByLimit = false;
            string s = (sql ?? "").Trim();
            if (s.EndsWith(";")) s = s.Substring(0, s.Length - 1).TrimEnd();
            if (s.Length == 0 || maxRows <= 0) return s;

            List<int> dummyLines;
            List<SqlToken> code = FilterCodeTokens(Tokenize(s, out dummyLines));
            if (code.Count == 0) return s;

            int firstStart = 0;
            while (firstStart < code.Count && code[firstStart].Kind == SqlTokenKind.LParen) firstStart++;
            if (firstStart < code.Count && code[firstStart].Kind == SqlTokenKind.Word)
            {
                string head = code[firstStart].Upper;
                if (head == "SHOW" || head == "DESCRIBE" || head == "DESC" || head == "EXPLAIN")
                {
                    return s; // SHOW/EXPLAIN in MySQL does not accept trailing LIMIT
                }
            }

            // Detect top-level LIMIT at depth 0 near the end of query
            int depth = 0;
            int outerLimitIdx = -1;
            for (int i = 0; i < code.Count; i++)
            {
                if (code[i].Kind == SqlTokenKind.LParen) depth++;
                else if (code[i].Kind == SqlTokenKind.RParen) depth = Math.Max(0, depth - 1);
                else if (depth == 0 && code[i].Kind == SqlTokenKind.Word && code[i].Upper == "LIMIT")
                {
                    outerLimitIdx = i;
                }
            }

            if (outerLimitIdx >= 0)
            {
                // Replace LIMIT count if it exceeds maxRows, avoiding subquery wrapper issues on duplicate SELECT * join columns
                if (outerLimitIdx + 1 < code.Count && code[outerLimitIdx + 1].Kind == SqlTokenKind.Number)
                {
                    if (outerLimitIdx + 3 < code.Count && code[outerLimitIdx + 2].Kind == SqlTokenKind.Comma && code[outerLimitIdx + 3].Kind == SqlTokenKind.Number)
                    {
                        int curLim2;
                        if (int.TryParse(code[outerLimitIdx + 3].Text, out curLim2) && curLim2 > maxRows)
                        {
                            truncatedByLimit = true;
                            SqlToken t2 = code[outerLimitIdx + 3];
                            return s.Substring(0, t2.Start) + maxRows.ToString(CultureInfo.InvariantCulture) + s.Substring(t2.End);
                        }
                        return s;
                    }
                    int curLim;
                    if (int.TryParse(code[outerLimitIdx + 1].Text, out curLim) && curLim > maxRows)
                    {
                        truncatedByLimit = true;
                        SqlToken t1 = code[outerLimitIdx + 1];
                        return s.Substring(0, t1.Start) + maxRows.ToString(CultureInfo.InvariantCulture) + s.Substring(t1.End);
                    }
                }
                return s;
            }

            truncatedByLimit = true;
            return s + " LIMIT " + maxRows.ToString(CultureInfo.InvariantCulture);
        }

        public static SqlAnalysisPlan Parse(string sql)
        {
            SqlAnalysisPlan plan = new SqlAnalysisPlan();
            plan.OriginalSql = sql ?? "";

            List<int> lineStarts;
            List<SqlToken> all = Tokenize(plan.OriginalSql, out lineStarts);
            plan.LineStarts = lineStarts;
            List<SqlToken> code = FilterCodeTokens(all);
            if (code.Count == 0)
            {
                plan.ParseWarning = "请输入要逐位核对的 SELECT / WITH 查询 SQL。";
                return plan;
            }

            // Split statements by top-level semicolons
            List<int[]> stmts = new List<int[]>();
            int depth = 0;
            int sStart = 0;
            for (int i = 0; i < code.Count; i++)
            {
                if (code[i].Kind == SqlTokenKind.LParen) depth++;
                else if (code[i].Kind == SqlTokenKind.RParen) depth = Math.Max(0, depth - 1);
                else if (code[i].Kind == SqlTokenKind.Semicolon && depth == 0)
                {
                    if (i > sStart) stmts.Add(new int[] { sStart, i });
                    sStart = i + 1;
                }
            }
            if (sStart < code.Count) stmts.Add(new int[] { sStart, code.Count });

            for (int sIdx = 0; sIdx < stmts.Count; sIdx++)
            {
                int st = stmts[sIdx][0];
                int en = stmts[sIdx][1];
                if (st >= en) continue;

                string stmtPrefix = stmts.Count > 1 ? string.Format("[语句{0}] ", sIdx + 1) : "";
                string stmtRaw = plan.OriginalSql.Substring(code[st].Start, code[en - 1].End - code[st].Start);
                string errReason;
                if (!IsSafeReadOnlyQuery(stmtRaw, out errReason))
                {
                    AddCheckpoint(plan, new SqlCheckpoint
                    {
                        IndentLevel = 0,
                        Category = "READONLY_WARN",
                        Label = stmtPrefix + "⚠ " + errReason,
                        StartOffset = code[st].Start,
                        EndOffset = code[en - 1].End,
                        ScopeStartOffset = code[st].Start,
                        ScopeEndOffset = code[en - 1].End,
                        Line = code[st].Line,
                        CutoffSql = "",
                        CountSql = "",
                        IsExecutable = false,
                        ShowInTree = true
                    });
                    continue;
                }

                string headKw = code[st].Kind == SqlTokenKind.Word ? code[st].Upper : "";
                if (headKw == "SHOW" || headKw == "DESCRIBE" || headKw == "DESC" || headKw == "EXPLAIN")
                {
                    AddCheckpoint(plan, new SqlCheckpoint
                    {
                        IndentLevel = 0,
                        Category = "FINAL",
                        Label = stmtPrefix + headKw + " 命令查询",
                        StartOffset = code[st].Start,
                        EndOffset = code[en - 1].End,
                        ScopeStartOffset = code[st].Start,
                        ScopeEndOffset = code[en - 1].End,
                        Line = code[st].Line,
                        CutoffSql = stmtRaw,
                        CountSql = "",
                        IsExecutable = true,
                        ShowInTree = true
                    });
                    continue;
                }

                ParseQueryExpression(plan, code, st, en, "", false, stmtPrefix, 0, code[st].Start);
            }

            return plan;
        }

        private static void AddCheckpoint(SqlAnalysisPlan plan, SqlCheckpoint cp)
        {
            cp.OrderIndex = plan.AllCheckpoints.Count;
            cp.Id = string.Format("CP_{0}_{1}", cp.OrderIndex + 1, cp.Category);
            plan.AllCheckpoints.Add(cp);
            if (cp.ShowInTree)
            {
                plan.TreeCheckpoints.Add(cp);
            }
        }

        private static string SliceRaw(string sql, List<SqlToken> code, int startTok, int endTokExclusive)
        {
            if (startTok >= endTokExclusive || startTok < 0 || endTokExclusive > code.Count) return "";
            return sql.Substring(code[startTok].Start, code[endTokExclusive - 1].End - code[startTok].Start);
        }

        private static int FindMatchingRParen(List<SqlToken> code, int lpIdx, int limitEnd)
        {
            int d = 0;
            for (int i = lpIdx; i < limitEnd; i++)
            {
                if (code[i].Kind == SqlTokenKind.LParen) d++;
                else if (code[i].Kind == SqlTokenKind.RParen)
                {
                    d--;
                    if (d == 0) return i;
                }
            }
            return limitEnd - 1;
        }

        private static string BuildWithPrefix(List<string> cteDefs, bool isRecursive)
        {
            if (cteDefs == null || cteDefs.Count == 0) return "";
            return (isRecursive ? "WITH RECURSIVE " : "WITH ") + string.Join(",\r\n", cteDefs.ToArray()) + "\r\n";
        }

        private static void ParseQueryExpression(
            SqlAnalysisPlan plan,
            List<SqlToken> code,
            int tokStart,
            int tokEnd,
            string inheritedCtePrefix,
            bool inheritedRecursive,
            string labelPrefix,
            int baseIndent,
            int rootScopeStart)
        {
            if (tokStart >= tokEnd) return;

            // Unwrap completely enclosing parentheses ((SELECT ...)) when single matched pair covers whole slice
            while (tokStart < tokEnd && code[tokStart].Kind == SqlTokenKind.LParen)
            {
                int match = FindMatchingRParen(code, tokStart, tokEnd);
                if (match == tokEnd - 1)
                {
                    tokStart++;
                    tokEnd--;
                }
                else break;
            }
            if (tokStart >= tokEnd) return;

            // Handle WITH [RECURSIVE] cte1 AS (...), cte2 AS (...) <main_query>
            if (code[tokStart].Kind == SqlTokenKind.Word && code[tokStart].Upper == "WITH")
            {
                int pos = tokStart + 1;
                bool isRecursive = inheritedRecursive;
                if (pos < tokEnd && code[pos].Kind == SqlTokenKind.Word && code[pos].Upper == "RECURSIVE")
                {
                    isRecursive = true;
                    pos++;
                }

                List<string> cteDefs = new List<string>();
                if (!string.IsNullOrEmpty(inheritedCtePrefix))
                {
                    // Rare nested WITH inside parent WITH; preserve parent by keeping string intact as prefix if ever encountered
                }

                while (pos < tokEnd)
                {
                    SqlToken nameTok = code[pos];
                    if (nameTok.Kind != SqlTokenKind.Word && nameTok.Kind != SqlTokenKind.QuotedIdent) break;
                    int cteDefStartTok = pos;
                    pos++;

                    // Optional column alias list: cte(a, b)
                    if (pos < tokEnd && code[pos].Kind == SqlTokenKind.LParen)
                    {
                        pos = FindMatchingRParen(code, pos, tokEnd) + 1;
                    }

                    if (pos < tokEnd && code[pos].Kind == SqlTokenKind.Word && code[pos].Upper == "AS")
                    {
                        pos++;
                    }
                    else break;

                    // Optional MATERIALIZED / NOT MATERIALIZED hint (SQLite / PG)
                    if (pos + 1 < tokEnd && code[pos].Kind == SqlTokenKind.Word && code[pos].Upper == "NOT" && code[pos + 1].Upper == "MATERIALIZED")
                        pos += 2;
                    else if (pos < tokEnd && code[pos].Kind == SqlTokenKind.Word && code[pos].Upper == "MATERIALIZED")
                        pos++;

                    if (pos >= tokEnd || code[pos].Kind != SqlTokenKind.LParen) break;
                    int lp = pos;
                    int rp = FindMatchingRParen(code, lp, tokEnd);

                    string prefixBeforeSelf = BuildWithPrefix(cteDefs, isRecursive);
                    string cteLabel = string.Format("{0}[CTE: {1}] ", labelPrefix, TrimQuotes(nameTok.Text));
                    ParseQueryExpression(plan, code, lp + 1, rp, prefixBeforeSelf, isRecursive, cteLabel, baseIndent + 1, code[lp + 1 < rp ? lp + 1 : lp].Start);

                    string rawThisCte = SliceRaw(plan.OriginalSql, code, cteDefStartTok, rp + 1);
                    cteDefs.Add(rawThisCte);
                    string prefixInclSelf = BuildWithPrefix(cteDefs, isRecursive);
                    string safeIdent = FormatSafeIdentForSelect(nameTok);

                    AddCheckpoint(plan, new SqlCheckpoint
                    {
                        IndentLevel = baseIndent,
                        Category = "CTE",
                        Label = string.Format("{0}[CTE: {1}] 完整输出", labelPrefix, TrimQuotes(nameTok.Text)),
                        StartOffset = code[rp].Start,
                        EndOffset = code[rp].End,
                        ScopeStartOffset = code[cteDefStartTok].Start,
                        ScopeEndOffset = code[rp].End,
                        Line = code[rp].Line,
                        CutoffSql = prefixInclSelf + "SELECT * FROM " + safeIdent,
                        CountSql = prefixInclSelf + "SELECT COUNT(*) AS _cnt FROM " + safeIdent,
                        ShowInTree = true
                    });

                    pos = rp + 1;
                    if (pos < tokEnd && code[pos].Kind == SqlTokenKind.Comma)
                    {
                        pos++;
                        continue;
                    }
                    break;
                }

                string fullPrefix = (!string.IsNullOrEmpty(inheritedCtePrefix) ? inheritedCtePrefix : "") + BuildWithPrefix(cteDefs, isRecursive);
                if (pos < tokEnd)
                {
                    string mainLabel = string.IsNullOrEmpty(labelPrefix) ? "[主查询] " : labelPrefix;
                    ParseQueryExpression(plan, code, pos, tokEnd, fullPrefix, isRecursive, mainLabel, baseIndent, rootScopeStart);
                }
                return;
            }

            // Split top-level UNION / UNION ALL / INTERSECT / EXCEPT branches
            List<int[]> branches = new List<int[]>();
            List<string> branchOps = new List<string>();
            int d = 0;
            int bStart = tokStart;
            for (int i = tokStart; i < tokEnd; i++)
            {
                if (code[i].Kind == SqlTokenKind.LParen) d++;
                else if (code[i].Kind == SqlTokenKind.RParen) d = Math.Max(0, d - 1);
                else if (d == 0 && code[i].Kind == SqlTokenKind.Word &&
                    (code[i].Upper == "UNION" || code[i].Upper == "INTERSECT" || code[i].Upper == "EXCEPT"))
                {
                    if (i > bStart)
                    {
                        branches.Add(new int[] { bStart, i });
                        string opName = code[i].Upper;
                        int nextStart = i + 1;
                        if (nextStart < tokEnd && code[nextStart].Kind == SqlTokenKind.Word &&
                            (code[nextStart].Upper == "ALL" || code[nextStart].Upper == "DISTINCT"))
                        {
                            opName += " " + code[nextStart].Upper;
                            nextStart++;
                        }
                        branchOps.Add(opName);
                        bStart = nextStart;
                        i = nextStart - 1;
                    }
                }
            }
            if (bStart < tokEnd) branches.Add(new int[] { bStart, tokEnd });

            if (branches.Count > 1)
            {
                for (int b = 0; b < branches.Count; b++)
                {
                    int bs = branches[b][0];
                    int be = branches[b][1];
                    string bLabel = string.Format("{0}分支{1}·", labelPrefix, b + 1);
                    ParseQueryExpression(plan, code, bs, be, inheritedCtePrefix, inheritedRecursive, bLabel, baseIndent + 1, code[bs].Start);

                    if (b > 0)
                    {
                        string combinedSql = inheritedCtePrefix + SliceRaw(plan.OriginalSql, code, branches[0][0], be);
                        AddCheckpoint(plan, new SqlCheckpoint
                        {
                            IndentLevel = baseIndent,
                            Category = "UNION",
                            Label = string.Format("{0}{1} 合并截止分支{2}", labelPrefix, branchOps[b - 1], b + 1),
                            StartOffset = code[be - 1].Start,
                            EndOffset = code[be - 1].End,
                            ScopeStartOffset = rootScopeStart,
                            ScopeEndOffset = code[be - 1].End,
                            Line = code[bs].Line,
                            CutoffSql = combinedSql,
                            CountSql = inheritedCtePrefix + "SELECT COUNT(*) AS _cnt FROM (" + SliceRaw(plan.OriginalSql, code, branches[0][0], be) + ") _dp_u",
                            ShowInTree = true
                        });
                    }
                }
                return;
            }

            // Single SELECT block (or parenthesized SELECT block)
            if (code[tokStart].Kind == SqlTokenKind.Word && code[tokStart].Upper == "SELECT")
            {
                ParseSelectBlock(plan, code, tokStart, tokEnd, inheritedCtePrefix, labelPrefix, baseIndent, rootScopeStart);
            }
        }

        private static void ParseSelectBlock(
            SqlAnalysisPlan plan,
            List<SqlToken> code,
            int tokStart,
            int tokEnd,
            string ctePrefix,
            string labelPrefix,
            int baseIndent,
            int rootScopeStart)
        {
            int pos = tokStart + 1; // past SELECT
            string selectMod = "";
            if (pos < tokEnd && code[pos].Kind == SqlTokenKind.Word &&
                (code[pos].Upper == "DISTINCT" || code[pos].Upper == "DISTINCTROW"))
            {
                selectMod = code[pos].Upper + " ";
                pos++;
            }
            else if (pos < tokEnd && code[pos].Kind == SqlTokenKind.Word && code[pos].Upper == "ALL")
            {
                pos++;
            }

            int selectListStart = pos;
            int fromTok = -1;
            int whereTok = -1;
            int groupTok = -1;
            int havingTok = -1;
            int windowTok = -1;
            int orderTok = -1;
            int limitTok = -1;

            int depth = 0;
            for (int i = selectListStart; i < tokEnd; i++)
            {
                if (code[i].Kind == SqlTokenKind.LParen) depth++;
                else if (code[i].Kind == SqlTokenKind.RParen) depth = Math.Max(0, depth - 1);
                else if (depth == 0 && code[i].Kind == SqlTokenKind.Word)
                {
                    string u = code[i].Upper;
                    if (u == "FROM" && fromTok < 0) fromTok = i;
                    else if (u == "WHERE" && whereTok < 0) whereTok = i;
                    else if (u == "GROUP" && groupTok < 0 && i + 1 < tokEnd && code[i + 1].Kind == SqlTokenKind.Word && code[i + 1].Upper == "BY") groupTok = i;
                    else if (u == "HAVING" && havingTok < 0) havingTok = i;
                    else if (u == "WINDOW" && windowTok < 0 && i + 2 < tokEnd && code[i + 2].Kind == SqlTokenKind.Word && code[i + 2].Upper == "AS") windowTok = i;
                    else if (u == "ORDER" && orderTok < 0 && i + 1 < tokEnd && code[i + 1].Kind == SqlTokenKind.Word && code[i + 1].Upper == "BY") orderTok = i;
                    else if (u == "LIMIT" && limitTok < 0) limitTok = i;
                }
            }

            int selectListEnd = FirstPositiveMin(tokEnd, fromTok, whereTok, groupTok, havingTok, windowTok, orderTok, limitTok);
            string selectListRaw = SliceRaw(plan.OriginalSql, code, selectListStart, selectListEnd);
            List<SelectItemPart> selectItems = SplitSelectItems(plan.OriginalSql, code, selectListStart, selectListEnd);

            // Handle scalar SELECT without FROM (e.g. SELECT 1+1 AS x)
            if (fromTok < 0)
            {
                for (int j = 0; j < selectItems.Count; j++)
                {
                    SelectItemPart item = selectItems[j];
                    string projSql = BuildSelectProjection(selectItems, j);
                    string qSql = ctePrefix + "SELECT " + selectMod + projSql;
                    AddCheckpoint(plan, new SqlCheckpoint
                    {
                        IndentLevel = baseIndent + 1,
                        Category = "SELECT_COL",
                        Label = string.Format("{0}计算列: {1}", labelPrefix, ShortLabel(item.DisplayName, 26)),
                        StartOffset = item.StartOffset,
                        EndOffset = item.EndOffset,
                        ScopeStartOffset = rootScopeStart,
                        ScopeEndOffset = item.EndOffset,
                        Line = code[item.StartTok].Line,
                        CutoffSql = qSql,
                        CountSql = "",
                        FocusColumnName = item.IsStar ? "" : item.DisplayName,
                        ShowInTree = item.IsComputedOrAliased || selectItems.Count <= 6
                    });
                }
                return;
            }

            int fromContentStart = fromTok + 1;
            int fromClauseEnd = FirstPositiveMin(tokEnd, whereTok, groupTok, havingTok, windowTok, orderTok, limitTok);

            // Split FROM base vs JOIN clauses
            int firstJoinTok = -1;
            List<int> joinStarts = new List<int>();
            List<string> joinKeywords = new List<string>();
            depth = 0;
            for (int i = fromContentStart; i < fromClauseEnd; i++)
            {
                if (code[i].Kind == SqlTokenKind.LParen) depth++;
                else if (code[i].Kind == SqlTokenKind.RParen) depth = Math.Max(0, depth - 1);
                else if (depth == 0)
                {
                    int jKwCount;
                    string jKwName;
                    if (IsJoinClauseStart(code, i, fromClauseEnd, out jKwCount, out jKwName))
                    {
                        if (firstJoinTok < 0) firstJoinTok = i;
                        joinStarts.Add(i);
                        joinKeywords.Add(jKwName);
                        i += jKwCount - 1;
                    }
                }
            }

            int fromBaseEnd = firstJoinTok >= 0 ? firstJoinTok : fromClauseEnd;
            string fromBaseRaw = SliceRaw(plan.OriginalSql, code, fromContentStart, fromBaseEnd);

            // 1. Parse subqueries inside FROM base first (bottom-up logical flow)
            ParseNestedSubqueriesInRange(plan, code, fromContentStart, fromBaseEnd, ctePrefix, labelPrefix + "子查询·", baseIndent + 1);

            string fromClausePrefix = "FROM " + fromBaseRaw;
            AddCheckpoint(plan, new SqlCheckpoint
            {
                IndentLevel = baseIndent,
                Category = "FROM",
                Label = string.Format("{0}FROM {1}", labelPrefix, ShortLabel(ExtractTableDisplay(fromBaseRaw), 24)),
                StartOffset = code[fromTok].Start,
                EndOffset = code[fromBaseEnd - 1].End,
                ScopeStartOffset = rootScopeStart,
                ScopeEndOffset = code[fromBaseEnd - 1].End,
                Line = code[fromTok].Line,
                CutoffSql = ctePrefix + "SELECT * " + fromClausePrefix,
                CountSql = ctePrefix + "SELECT COUNT(*) AS _cnt " + fromClausePrefix,
                ShowInTree = true
            });

            // 2. Parse JOINs in order
            List<string> joinSqls = new List<string>();
            StringBuilder joinsAcc = new StringBuilder();
            for (int j = 0; j < joinStarts.Count; j++)
            {
                int jStart = joinStarts[j];
                int jEnd = (j + 1 < joinStarts.Count) ? joinStarts[j + 1] : fromClauseEnd;
                ParseNestedSubqueriesInRange(plan, code, jStart, jEnd, ctePrefix, labelPrefix + "JOIN子查询·", baseIndent + 1);

                string joinRaw = SliceRaw(plan.OriginalSql, code, jStart, jEnd);
                joinSqls.Add(joinRaw);
                joinsAcc.Append(" ").Append(joinRaw);
                string curFromAndJoins = fromClausePrefix + joinsAcc.ToString();

                AddCheckpoint(plan, new SqlCheckpoint
                {
                    IndentLevel = baseIndent,
                    Category = "JOIN",
                    Label = string.Format("{0}{1} {2}", labelPrefix, joinKeywords[j], ShortLabel(ExtractJoinTargetName(code, jStart, jEnd), 18)),
                    StartOffset = code[jStart].Start,
                    EndOffset = code[jEnd - 1].End,
                    ScopeStartOffset = rootScopeStart,
                    ScopeEndOffset = code[jEnd - 1].End,
                    Line = code[jStart].Line,
                    CutoffSql = ctePrefix + "SELECT * " + curFromAndJoins,
                    CountSql = ctePrefix + "SELECT COUNT(*) AS _cnt " + curFromAndJoins,
                    ShowInTree = true
                });
            }

            string allFromJoinsSql = fromClausePrefix + joinsAcc.ToString();
            string fullWhereSql = "";

            // 3. Parse WHERE clause (and safe top-level AND prefixes, handling BETWEEN ... AND ...)
            if (whereTok >= 0)
            {
                int wContentStart = whereTok + 1;
                int wEnd = FirstPositiveMin(tokEnd, groupTok, havingTok, windowTok, orderTok, limitTok);
                ParseNestedSubqueriesInRange(plan, code, wContentStart, wEnd, ctePrefix, labelPrefix + "WHERE子查询·", baseIndent + 1);

                string whereContentRaw = SliceRaw(plan.OriginalSql, code, wContentStart, wEnd);
                fullWhereSql = " WHERE " + whereContentRaw;

                List<int[]> andSlices = SplitSafeWhereAndTerms(code, wContentStart, wEnd);
                if (andSlices.Count > 1)
                {
                    StringBuilder whereAcc = new StringBuilder();
                    for (int t = 0; t < andSlices.Count; t++)
                    {
                        int tStart = andSlices[t][0];
                        int tEnd = andSlices[t][1];
                        string termRaw = SliceRaw(plan.OriginalSql, code, tStart, tEnd);
                        if (t == 0) whereAcc.Append(termRaw);
                        else whereAcc.Append(" AND ").Append(termRaw);

                        string partialWhere = " WHERE " + whereAcc.ToString();
                        int spanStart = (t == 0) ? code[whereTok].Start : code[tStart - 1].Start;
                        AddCheckpoint(plan, new SqlCheckpoint
                        {
                            IndentLevel = baseIndent + (t > 0 ? 1 : 0),
                            Category = "WHERE",
                            Label = string.Format("{0}{1} {2}", labelPrefix, t == 0 ? "WHERE" : "AND", ShortLabel(CollapseWhitespace(termRaw), 22)),
                            StartOffset = spanStart,
                            EndOffset = code[tEnd - 1].End,
                            ScopeStartOffset = rootScopeStart,
                            ScopeEndOffset = code[tEnd - 1].End,
                            Line = code[spanStart == code[whereTok].Start ? whereTok : (tStart - 1)].Line,
                            CutoffSql = ctePrefix + "SELECT * " + allFromJoinsSql + partialWhere,
                            CountSql = ctePrefix + "SELECT COUNT(*) AS _cnt " + allFromJoinsSql + partialWhere,
                            ShowInTree = true
                        });
                    }
                }
                else
                {
                    AddCheckpoint(plan, new SqlCheckpoint
                    {
                        IndentLevel = baseIndent,
                        Category = "WHERE",
                        Label = string.Format("{0}WHERE {1}", labelPrefix, ShortLabel(CollapseWhitespace(whereContentRaw), 22)),
                        StartOffset = code[whereTok].Start,
                        EndOffset = code[wEnd - 1].End,
                        ScopeStartOffset = rootScopeStart,
                        ScopeEndOffset = code[wEnd - 1].End,
                        Line = code[whereTok].Line,
                        CutoffSql = ctePrefix + "SELECT * " + allFromJoinsSql + fullWhereSql,
                        CountSql = ctePrefix + "SELECT COUNT(*) AS _cnt " + allFromJoinsSql + fullWhereSql,
                        ShowInTree = true
                    });
                }
            }

            // 4. Parse GROUP BY, HAVING, WINDOW, ORDER BY, LIMIT
            string fullGroupSql = "";
            int gEnd = -1;
            if (groupTok >= 0)
            {
                gEnd = FirstPositiveMin(tokEnd, havingTok, windowTok, orderTok, limitTok);
                string groupContentRaw = SliceRaw(plan.OriginalSql, code, groupTok + 2, gEnd);
                fullGroupSql = " GROUP BY " + groupContentRaw;
            }

            string fullHavingSql = "";
            int hEnd = -1;
            if (havingTok >= 0)
            {
                hEnd = FirstPositiveMin(tokEnd, windowTok, orderTok, limitTok);
                fullHavingSql = " HAVING " + SliceRaw(plan.OriginalSql, code, havingTok + 1, hEnd);
            }

            string fullWindowSql = "";
            if (windowTok >= 0)
            {
                int winEnd = FirstPositiveMin(tokEnd, orderTok, limitTok);
                fullWindowSql = " WINDOW " + SliceRaw(plan.OriginalSql, code, windowTok + 1, winEnd);
            }

            string fullOrderSql = "";
            int oEnd = -1;
            if (orderTok >= 0)
            {
                oEnd = FirstPositiveMin(tokEnd, limitTok);
                fullOrderSql = " ORDER BY " + SliceRaw(plan.OriginalSql, code, orderTok + 2, oEnd);
            }

            string fullLimitSql = "";
            if (limitTok >= 0)
            {
                fullLimitSql = " LIMIT " + SliceRaw(plan.OriginalSql, code, limitTok + 1, tokEnd);
            }

            // Determine whether query performs grouping or DISTINCT
            bool hasAggregateOrDistinct = groupTok >= 0 || !string.IsNullOrEmpty(selectMod) || ContainsAggregateKeyword(code, selectListStart, selectListEnd);

            if (groupTok >= 0)
            {
                string gQuery = ctePrefix + "SELECT " + selectMod + selectListRaw + " " + allFromJoinsSql + fullWhereSql + fullGroupSql + fullWindowSql;
                AddCheckpoint(plan, new SqlCheckpoint
                {
                    IndentLevel = baseIndent,
                    Category = "GROUP",
                    Label = string.Format("{0}GROUP BY {1}", labelPrefix, ShortLabel(CollapseWhitespace(SliceRaw(plan.OriginalSql, code, groupTok + 2, gEnd)), 20)),
                    StartOffset = code[groupTok].Start,
                    EndOffset = code[gEnd - 1].End,
                    ScopeStartOffset = rootScopeStart,
                    ScopeEndOffset = code[gEnd - 1].End,
                    Line = code[groupTok].Line,
                    CutoffSql = gQuery,
                    CountSql = ctePrefix + "SELECT COUNT(*) AS _cnt FROM (SELECT 1 " + allFromJoinsSql + fullWhereSql + fullGroupSql + ") _dp_g",
                    ShowInTree = true
                });
            }

            // 5. Parse SELECT item expressions (and scalar subqueries inside SELECT items)
            // Placed after FROM/JOIN/WHERE/GROUP so step-by-step flow hits aggregated/filtered rows before inspecting column calculations!
            for (int j = 0; j < selectItems.Count; j++)
            {
                SelectItemPart item = selectItems[j];
                ParseNestedSubqueriesInRange(plan, code, item.StartTok, item.EndTok, ctePrefix, labelPrefix + "列子查询·", baseIndent + 1);

                string projSql = BuildSelectProjection(selectItems, j);
                string colCutoffSql = ctePrefix + "SELECT " + selectMod + projSql + " " + allFromJoinsSql + fullWhereSql + fullGroupSql + fullWindowSql;
                string colCountSql = hasAggregateOrDistinct
                    ? (groupTok >= 0
                        ? (ctePrefix + "SELECT COUNT(*) AS _cnt FROM (SELECT 1 " + allFromJoinsSql + fullWhereSql + fullGroupSql + ") _dp_sg")
                        : (ctePrefix + "SELECT COUNT(*) AS _cnt FROM (" + colCutoffSql + ") _dp_sd"))
                    : (ctePrefix + "SELECT COUNT(*) AS _cnt " + allFromJoinsSql + fullWhereSql);

                bool showColInTree = item.IsComputedOrAliased || (selectItems.Count <= 5 && !item.IsStar);
                AddCheckpoint(plan, new SqlCheckpoint
                {
                    IndentLevel = baseIndent + 1,
                    Category = "SELECT_COL",
                    Label = string.Format("{0}计算列: {1}", labelPrefix, ShortLabel(item.DisplayName, 22)),
                    StartOffset = item.StartOffset,
                    EndOffset = item.EndOffset,
                    ScopeStartOffset = rootScopeStart,
                    ScopeEndOffset = item.EndOffset,
                    Line = code[item.StartTok].Line,
                    CutoffSql = colCutoffSql,
                    CountSql = colCountSql,
                    FocusColumnName = item.IsStar ? "" : item.DisplayName,
                    ShowInTree = showColInTree
                });
            }

            // Also cover clicking directly on the `SELECT` keyword line -> maps to projected table before HAVING/ORDER/LIMIT
            AddCheckpoint(plan, new SqlCheckpoint
            {
                IndentLevel = baseIndent,
                Category = "SELECT_COL",
                Label = string.Format("{0}SELECT 全列输出", labelPrefix),
                StartOffset = code[tokStart].Start,
                EndOffset = code[Math.Max(tokStart, selectListEnd - 1)].End,
                ScopeStartOffset = rootScopeStart,
                ScopeEndOffset = code[Math.Max(tokStart, selectListEnd - 1)].End,
                Line = code[tokStart].Line,
                CutoffSql = ctePrefix + "SELECT " + selectMod + selectListRaw + " " + allFromJoinsSql + fullWhereSql + fullGroupSql + fullWindowSql,
                CountSql = hasAggregateOrDistinct
                    ? (ctePrefix + "SELECT COUNT(*) AS _cnt FROM (SELECT 1 " + allFromJoinsSql + fullWhereSql + fullGroupSql + ") _dp_sa")
                    : (ctePrefix + "SELECT COUNT(*) AS _cnt " + allFromJoinsSql + fullWhereSql),
                ShowInTree = false
            });

            if (havingTok >= 0)
            {
                string havQuery = ctePrefix + "SELECT " + selectMod + selectListRaw + " " + allFromJoinsSql + fullWhereSql + fullGroupSql + fullHavingSql + fullWindowSql;
                AddCheckpoint(plan, new SqlCheckpoint
                {
                    IndentLevel = baseIndent,
                    Category = "HAVING",
                    Label = string.Format("{0}HAVING {1}", labelPrefix, ShortLabel(CollapseWhitespace(SliceRaw(plan.OriginalSql, code, havingTok + 1, hEnd)), 20)),
                    StartOffset = code[havingTok].Start,
                    EndOffset = code[hEnd - 1].End,
                    ScopeStartOffset = rootScopeStart,
                    ScopeEndOffset = code[hEnd - 1].End,
                    Line = code[havingTok].Line,
                    CutoffSql = havQuery,
                    CountSql = ctePrefix + "SELECT COUNT(*) AS _cnt FROM (SELECT 1 " + allFromJoinsSql + fullWhereSql + fullGroupSql + fullHavingSql + ") _dp_h",
                    ShowInTree = true
                });
            }

            if (orderTok >= 0 && limitTok >= 0)
            {
                string ordQuery = ctePrefix + "SELECT " + selectMod + selectListRaw + " " + allFromJoinsSql + fullWhereSql + fullGroupSql + fullHavingSql + fullWindowSql + fullOrderSql;
                AddCheckpoint(plan, new SqlCheckpoint
                {
                    IndentLevel = baseIndent,
                    Category = "ORDER",
                    Label = string.Format("{0}ORDER BY (分页前排序)", labelPrefix),
                    StartOffset = code[orderTok].Start,
                    EndOffset = code[oEnd - 1].End,
                    ScopeStartOffset = rootScopeStart,
                    ScopeEndOffset = code[oEnd - 1].End,
                    Line = code[orderTok].Line,
                    CutoffSql = ordQuery,
                    CountSql = ctePrefix + "SELECT COUNT(*) AS _cnt FROM (SELECT 1 " + allFromJoinsSql + fullWhereSql + fullGroupSql + fullHavingSql + ") _dp_o",
                    ShowInTree = true
                });
            }

            // Final block output
            string finalQuery = ctePrefix + "SELECT " + selectMod + selectListRaw + " " + allFromJoinsSql + fullWhereSql + fullGroupSql + fullHavingSql + fullWindowSql + fullOrderSql + fullLimitSql;
            int finalAnchorTok = (orderTok >= 0 && limitTok < 0) ? orderTok : (limitTok >= 0 ? limitTok : (tokEnd - 1));
            string finalCat = "FINAL";
            string finalLabel = (orderTok >= 0 && limitTok < 0)
                ? string.Format("{0}ORDER BY / 最终结果", labelPrefix)
                : (limitTok >= 0 ? string.Format("{0}LIMIT / 最终结果", labelPrefix) : string.Format("{0}最终完整输出", labelPrefix));

            AddCheckpoint(plan, new SqlCheckpoint
            {
                IndentLevel = baseIndent,
                Category = finalCat,
                Label = finalLabel,
                StartOffset = code[finalAnchorTok].Start,
                EndOffset = code[tokEnd - 1].End,
                ScopeStartOffset = rootScopeStart,
                ScopeEndOffset = code[tokEnd - 1].End,
                Line = code[finalAnchorTok].Line,
                CutoffSql = finalQuery,
                CountSql = hasAggregateOrDistinct
                    ? (ctePrefix + "SELECT COUNT(*) AS _cnt FROM (SELECT 1 " + allFromJoinsSql + fullWhereSql + fullGroupSql + fullHavingSql + ") _dp_f")
                    : (ctePrefix + "SELECT COUNT(*) AS _cnt " + allFromJoinsSql + fullWhereSql),
                HasExplicitLimit = limitTok >= 0,
                ShowInTree = true
            });
        }

        private static void ParseNestedSubqueriesInRange(
            SqlAnalysisPlan plan,
            List<SqlToken> code,
            int rangeStart,
            int rangeEnd,
            string ctePrefix,
            string labelPrefix,
            int baseIndent)
        {
            for (int i = rangeStart; i < rangeEnd; i++)
            {
                if (code[i].Kind == SqlTokenKind.LParen)
                {
                    int rp = FindMatchingRParen(code, i, rangeEnd);
                    if (i + 1 < rp && code[i + 1].Kind == SqlTokenKind.Word &&
                        (code[i + 1].Upper == "SELECT" || code[i + 1].Upper == "WITH"))
                    {
                        ParseQueryExpression(plan, code, i + 1, rp, ctePrefix, false, labelPrefix, baseIndent, code[i + 1].Start);
                    }
                    i = rp; // Parsed recursively inside ParseQueryExpression already
                }
            }
        }

        private static List<SelectItemPart> SplitSelectItems(string sql, List<SqlToken> code, int startTok, int endTok)
        {
            List<SelectItemPart> items = new List<SelectItemPart>();
            int d = 0;
            int itemStart = startTok;
            for (int i = startTok; i < endTok; i++)
            {
                if (code[i].Kind == SqlTokenKind.LParen) d++;
                else if (code[i].Kind == SqlTokenKind.RParen) d = Math.Max(0, d - 1);
                else if (code[i].Kind == SqlTokenKind.Comma && d == 0)
                {
                    if (i > itemStart) items.Add(BuildSelectItemPart(sql, code, itemStart, i));
                    itemStart = i + 1;
                }
            }
            if (itemStart < endTok) items.Add(BuildSelectItemPart(sql, code, itemStart, endTok));
            return items;
        }

        private static SelectItemPart BuildSelectItemPart(string sql, List<SqlToken> code, int sTok, int eTok)
        {
            string raw = SliceRaw(sql, code, sTok, eTok).Trim();
            bool isStar = (eTok == sTok + 1 && code[sTok].Kind == SqlTokenKind.Star) ||
                          (eTok >= sTok + 3 && code[eTok - 1].Kind == SqlTokenKind.Star && code[eTok - 2].Kind == SqlTokenKind.Dot);

            // Detect alias (`expr AS alias` or `expr alias`) at top paren depth 0
            string displayName = "";
            bool hasAlias = false;
            int d = 0;
            int lastAsAtDepth0 = -1;
            for (int i = sTok; i < eTok; i++)
            {
                if (code[i].Kind == SqlTokenKind.LParen) d++;
                else if (code[i].Kind == SqlTokenKind.RParen) d = Math.Max(0, d - 1);
                else if (d == 0 && code[i].Kind == SqlTokenKind.Word && code[i].Upper == "AS")
                {
                    lastAsAtDepth0 = i;
                }
            }

            if (lastAsAtDepth0 >= 0 && lastAsAtDepth0 + 1 < eTok)
            {
                displayName = TrimQuotes(code[eTok - 1].Text);
                hasAlias = true;
            }
            else if (eTok - sTok >= 2)
            {
                SqlToken prev = code[eTok - 2];
                SqlToken last = code[eTok - 1];
                if (prev.Kind != SqlTokenKind.Dot && prev.Kind != SqlTokenKind.Operator && prev.Kind != SqlTokenKind.Comma &&
                    (last.Kind == SqlTokenKind.Word || last.Kind == SqlTokenKind.QuotedIdent) &&
                    !string.Equals(last.Upper, "END", StringComparison.Ordinal))
                {
                    displayName = TrimQuotes(last.Text);
                    hasAlias = true;
                }
            }

            if (string.IsNullOrEmpty(displayName))
            {
                if (!isStar && eTok - sTok >= 3 && code[eTok - 2].Kind == SqlTokenKind.Dot)
                    displayName = TrimQuotes(code[eTok - 1].Text);
                else if (!isStar && eTok - sTok == 1)
                    displayName = TrimQuotes(code[sTok].Text);
                else
                    displayName = CollapseWhitespace(raw);
            }

            bool hasExprOps = false;
            for (int i = sTok; i < eTok; i++)
            {
                if (code[i].Kind == SqlTokenKind.LParen || code[i].Kind == SqlTokenKind.Operator ||
                    (code[i].Kind == SqlTokenKind.Word && code[i].Upper == "CASE"))
                {
                    hasExprOps = true;
                    break;
                }
            }

            return new SelectItemPart
            {
                StartTok = sTok,
                EndTok = eTok,
                StartOffset = code[sTok].Start,
                EndOffset = code[eTok - 1].End,
                RawWithAlias = raw,
                DisplayName = displayName,
                IsStar = isStar,
                IsComputedOrAliased = !isStar && (hasExprOps || hasAlias)
            };
        }

        private static string BuildSelectProjection(List<SelectItemPart> items, int upToInclusive)
        {
            List<string> segs = new List<string>(upToInclusive + 1);
            for (int i = 0; i <= upToInclusive && i < items.Count; i++)
            {
                segs.Add(items[i].RawWithAlias);
            }
            return string.Join(", ", segs.ToArray());
        }

        private static bool IsJoinClauseStart(List<SqlToken> code, int idx, int limitEnd, out int kwCount, out string kwLabel)
        {
            kwCount = 0;
            kwLabel = "";
            if (idx >= limitEnd || code[idx].Kind != SqlTokenKind.Word) return false;
            string u0 = code[idx].Upper;
            if (u0 == "JOIN" || u0 == "STRAIGHT_JOIN")
            {
                kwCount = 1;
                kwLabel = u0;
                return true;
            }
            if ((u0 == "INNER" || u0 == "CROSS") && idx + 1 < limitEnd && code[idx + 1].Upper == "JOIN")
            {
                kwCount = 2;
                kwLabel = u0 + " JOIN";
                return true;
            }
            if ((u0 == "LEFT" || u0 == "RIGHT" || u0 == "FULL"))
            {
                if (idx + 1 < limitEnd && code[idx + 1].Upper == "JOIN")
                {
                    kwCount = 2;
                    kwLabel = u0 + " JOIN";
                    return true;
                }
                if (idx + 2 < limitEnd && code[idx + 1].Upper == "OUTER" && code[idx + 2].Upper == "JOIN")
                {
                    kwCount = 3;
                    kwLabel = u0 + " JOIN";
                    return true;
                }
            }
            if (u0 == "NATURAL")
            {
                if (idx + 1 < limitEnd && code[idx + 1].Upper == "JOIN")
                {
                    kwCount = 2;
                    kwLabel = "NATURAL JOIN";
                    return true;
                }
                if (idx + 2 < limitEnd && (code[idx + 1].Upper == "LEFT" || code[idx + 1].Upper == "RIGHT") && code[idx + 2].Upper == "JOIN")
                {
                    kwCount = 3;
                    kwLabel = "NATURAL " + code[idx + 1].Upper + " JOIN";
                    return true;
                }
            }
            return false;
        }

        private static List<int[]> SplitSafeWhereAndTerms(List<SqlToken> code, int startTok, int endTok)
        {
            List<int[]> slices = new List<int[]>();
            if (startTok >= endTok) return slices;

            // Only split into cumulative AND steps if there is NO top-level OR / XOR (so operator precedence cannot change!)
            int d = 0;
            for (int i = startTok; i < endTok; i++)
            {
                if (code[i].Kind == SqlTokenKind.LParen) d++;
                else if (code[i].Kind == SqlTokenKind.RParen) d = Math.Max(0, d - 1);
                else if (d == 0 && code[i].Kind == SqlTokenKind.Word && (code[i].Upper == "OR" || code[i].Upper == "XOR"))
                {
                    slices.Add(new int[] { startTok, endTok });
                    return slices;
                }
            }

            d = 0;
            bool inBetween = false;
            int termStart = startTok;
            for (int i = startTok; i < endTok; i++)
            {
                if (code[i].Kind == SqlTokenKind.LParen) d++;
                else if (code[i].Kind == SqlTokenKind.RParen) d = Math.Max(0, d - 1);
                else if (d == 0 && code[i].Kind == SqlTokenKind.Word)
                {
                    string u = code[i].Upper;
                    if (u == "BETWEEN")
                    {
                        inBetween = true;
                    }
                    else if (u == "AND")
                    {
                        if (inBetween)
                        {
                            inBetween = false;
                        }
                        else if (i > termStart)
                        {
                            slices.Add(new int[] { termStart, i });
                            termStart = i + 1;
                        }
                    }
                }
            }
            if (termStart < endTok) slices.Add(new int[] { termStart, endTok });
            return slices;
        }

        private static bool ContainsAggregateKeyword(List<SqlToken> code, int startTok, int endTok)
        {
            for (int i = startTok; i < endTok; i++)
            {
                if (code[i].Kind == SqlTokenKind.Word && AggregateOrWindowKeywords.Contains(code[i].Upper))
                    return true;
            }
            return false;
        }

        private static int FirstPositiveMin(int cap, params int[] values)
        {
            int best = cap;
            for (int i = 0; i < values.Length; i++)
            {
                if (values[i] >= 0 && values[i] < best) best = values[i];
            }
            return best;
        }

        private static string ExtractTableDisplay(string fromRaw)
        {
            string c = CollapseWhitespace(fromRaw);
            if (c.StartsWith("(")) return "(子查询)";
            return c;
        }

        private static string ExtractJoinTargetName(List<SqlToken> code, int jStart, int jEnd)
        {
            int kwCount;
            string kwLabel;
            int i = jStart;
            if (IsJoinClauseStart(code, jStart, jEnd, out kwCount, out kwLabel))
            {
                i = jStart + kwCount;
            }
            if (i >= jEnd) return "表";
            if (code[i].Kind == SqlTokenKind.LParen) return "(子查询)";
            StringBuilder sb = new StringBuilder();
            for (int k = i; k < jEnd; k++)
            {
                if (code[k].Kind == SqlTokenKind.Word && (code[k].Upper == "ON" || code[k].Upper == "USING")) break;
                if (sb.Length > 0 && code[k].Kind != SqlTokenKind.Dot && code[k - 1].Kind != SqlTokenKind.Dot) sb.Append(" ");
                sb.Append(code[k].Text);
            }
            return sb.ToString();
        }

        private static string FormatSafeIdentForSelect(SqlToken tok)
        {
            string raw = TrimQuotes(tok.Text);
            return "`" + raw.Replace("`", "``") + "`";
        }

        private static string TrimQuotes(string s)
        {
            if (string.IsNullOrEmpty(s) || s.Length < 2) return s ?? "";
            char first = s[0], last = s[s.Length - 1];
            if ((first == '`' && last == '`') || (first == '"' && last == '"') || (first == '[' && last == ']'))
                return s.Substring(1, s.Length - 2);
            return s;
        }

        private static string CollapseWhitespace(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            return Regex.Replace(s.Trim(), @"\s+", " ");
        }

        private static string ShortLabel(string s, int maxLen)
        {
            string t = (s ?? "").Trim();
            if (t.Length <= maxLen) return t;
            return t.Substring(0, Math.Max(4, maxLen - 2)) + "..";
        }
    }
}
