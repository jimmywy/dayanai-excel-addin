using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Text;

namespace DataPrism.ExcelAddin
{
    public static class RibbonIconRenderer
    {
        private static readonly Dictionary<string, Bitmap> Cache = new Dictionary<string, Bitmap>(StringComparer.OrdinalIgnoreCase);

        public static Bitmap GetIcon(string iconId)
        {
            if (string.IsNullOrEmpty(iconId)) iconId = "default";
            Bitmap cached;
            if (Cache.TryGetValue(iconId, out cached))
            {
                return cached;
            }

            Bitmap bmp = new Bitmap(64, 64);
            using (Graphics g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.TextRenderingHint = TextRenderingHint.ClearTypeGridFit;
                g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                g.Clear(Color.Transparent);

                Color blue = Color.FromArgb(24, 90, 189);
                Color lightBlue = Color.FromArgb(219, 234, 254);
                Color orange = Color.FromArgb(234, 88, 12);
                Color lightOrange = Color.FromArgb(255, 237, 213);
                Color green = Color.FromArgb(16, 124, 65);
                Color lightGreen = Color.FromArgb(209, 250, 229);
                Color slate = Color.FromArgb(71, 85, 105);
                Color lightSlate = Color.FromArgb(241, 245, 249);
                Color amber = Color.FromArgb(217, 119, 6);

                switch (iconId)
                {
                    case "insert_ds":
                        // 3D orange cube + blue down-insert arrow
                        DrawCube(g, 10, 22, 44, 34, lightOrange, orange);
                        using (SolidBrush b = new SolidBrush(blue))
                        {
                            g.FillRectangle(b, 26, 4, 12, 16);
                            Point[] tri = new Point[] { new Point(16, 18), new Point(48, 18), new Point(32, 33) };
                            g.FillPolygon(b, tri);
                        }
                        break;

                    case "refresh_all":
                        DrawCube(g, 14, 22, 38, 34, lightSlate, slate);
                        using (Pen p = new Pen(green, 5f))
                        {
                            p.EndCap = LineCap.ArrowAnchor;
                            g.DrawArc(p, 14, 6, 36, 26, 200, 260);
                        }
                        break;

                    case "undo":
                        using (Pen p = new Pen(blue, 6f))
                        {
                            p.StartCap = LineCap.ArrowAnchor;
                            g.DrawArc(p, 12, 16, 40, 34, 190, 190);
                        }
                        break;

                    case "redo":
                        using (Pen p = new Pen(blue, 6f))
                        {
                            p.EndCap = LineCap.ArrowAnchor;
                            g.DrawArc(p, 12, 16, 40, 34, 170, 190);
                        }
                        break;

                    case "messages":
                        DrawSpeechBubble(g, 8, 10, 48, 36, lightBlue, blue);
                        DrawBadgeText(g, "i", blue, 26, 12, 22f);
                        break;

                    case "prompts":
                        DrawRoundedCard(g, 12, 14, 42, 40, lightSlate, slate);
                        using (SolidBrush b = new SolidBrush(amber))
                        {
                            g.FillEllipse(b, 6, 6, 28, 28);
                        }
                        DrawBadgeText(g, "?", Color.White, 13, 6, 19f);
                        break;

                    case "filter":
                        using (SolidBrush fb = new SolidBrush(lightBlue))
                        using (Pen fp = new Pen(blue, 3.5f))
                        {
                            Point[] funnel = new Point[] {
                                new Point(8, 12), new Point(56, 12),
                                new Point(38, 34), new Point(38, 54),
                                new Point(26, 48), new Point(26, 34)
                            };
                            g.FillPolygon(fb, funnel);
                            g.DrawPolygon(fp, funnel);
                        }
                        break;

                    case "sort":
                        DrawRoundedCard(g, 8, 8, 48, 48, lightSlate, slate);
                        DrawBadgeText(g, "A", blue, 12, 10, 16f);
                        DrawBadgeText(g, "Z", orange, 12, 32, 16f);
                        using (Pen sp = new Pen(green, 4.5f))
                        {
                            sp.EndCap = LineCap.ArrowAnchor;
                            g.DrawLine(sp, 42, 14, 42, 50);
                        }
                        break;

                    case "hierarchy":
                        DrawRoundedCard(g, 8, 8, 20, 16, lightBlue, blue);
                        DrawRoundedCard(g, 34, 24, 22, 15, lightGreen, green);
                        DrawRoundedCard(g, 34, 43, 22, 15, lightOrange, orange);
                        using (Pen hp = new Pen(slate, 3f))
                        {
                            g.DrawLine(hp, 18, 24, 18, 50);
                            g.DrawLine(hp, 18, 31, 34, 31);
                            g.DrawLine(hp, 18, 50, 34, 50);
                        }
                        break;

                    case "calc":
                        DrawRoundedCard(g, 12, 6, 40, 52, lightSlate, slate);
                        using (SolidBrush sb = new SolidBrush(blue))
                        {
                            g.FillRectangle(sb, 17, 12, 30, 13);
                        }
                        DrawBadgeText(g, "123", Color.White, 18, 11, 11f);
                        for (int r = 0; r < 3; r++)
                        {
                            for (int c = 0; c < 3; c++)
                            {
                                using (SolidBrush kb = new SolidBrush(r == 2 && c == 2 ? orange : Color.FromArgb(148, 163, 184)))
                                {
                                    g.FillRectangle(kb, 17 + c * 10, 30 + r * 8, 8, 6);
                                }
                            }
                        }
                        break;

                    case "member":
                        DrawRoundedCard(g, 22, 6, 20, 16, lightBlue, blue);
                        DrawRoundedCard(g, 8, 38, 20, 16, lightGreen, green);
                        DrawRoundedCard(g, 36, 38, 20, 16, lightGreen, green);
                        using (Pen mp = new Pen(slate, 3f))
                        {
                            g.DrawLine(mp, 32, 22, 18, 38);
                            g.DrawLine(mp, 32, 22, 46, 38);
                        }
                        break;

                    case "measure":
                        DrawRoundedCard(g, 8, 10, 48, 44, lightBlue, blue);
                        DrawBadgeText(g, ".00", blue, 12, 18, 18f);
                        break;

                    case "totals":
                        DrawRoundedCard(g, 8, 10, 48, 44, lightOrange, orange);
                        DrawBadgeText(g, "Σ", orange, 19, 13, 24f);
                        break;

                    case "save_comment":
                        DrawSpeechBubble(g, 6, 6, 42, 32, lightOrange, orange);
                        DrawFloppy(g, 28, 28, 30, 30, blue);
                        break;

                    case "new_comment":
                        DrawSpeechBubble(g, 8, 10, 46, 36, lightOrange, orange);
                        DrawBadgeText(g, "+", orange, 22, 11, 24f);
                        break;

                    case "del_comment":
                        DrawSpeechBubble(g, 8, 10, 46, 36, lightSlate, Color.FromArgb(220, 38, 38));
                        DrawBadgeText(g, "×", Color.FromArgb(220, 38, 38), 21, 11, 24f);
                        break;

                    case "toggle_comment":
                        DrawSpeechBubble(g, 8, 12, 48, 36, lightBlue, blue);
                        using (SolidBrush eb = new SolidBrush(green))
                        {
                            g.FillEllipse(eb, 24, 22, 16, 16);
                        }
                        break;

                    case "save_data":
                        DrawFloppy(g, 10, 8, 44, 48, green);
                        break;

                    case "recalc":
                        DrawRoundedCard(g, 12, 10, 40, 44, lightBlue, blue);
                        using (Pen rp = new Pen(orange, 4.5f))
                        {
                            rp.EndCap = LineCap.ArrowAnchor;
                            g.DrawArc(rp, 18, 18, 28, 28, 30, 290);
                        }
                        break;

                    case "lock":
                        using (Pen lp = new Pen(amber, 5f))
                        {
                            g.DrawArc(lp, 18, 8, 28, 28, 180, 180);
                        }
                        DrawRoundedCard(g, 12, 26, 40, 30, lightOrange, amber);
                        using (SolidBrush kb2 = new SolidBrush(amber))
                        {
                            g.FillEllipse(kb2, 28, 36, 8, 8);
                            g.FillRectangle(kb2, 30, 42, 4, 8);
                        }
                        break;

                    case "work_status":
                        DrawRoundedCard(g, 10, 6, 38, 48, lightSlate, slate);
                        using (Pen cp = new Pen(green, 5.5f))
                        {
                            g.DrawLines(cp, new Point[] { new Point(28, 42), new Point(38, 52), new Point(56, 30) });
                        }
                        break;

                    case "plan_display":
                        DrawRoundedCard(g, 8, 14, 48, 36, lightBlue, blue);
                        using (Pen ep = new Pen(blue, 3.5f))
                        {
                            g.DrawEllipse(ep, 16, 22, 32, 20);
                        }
                        using (SolidBrush pb = new SolidBrush(blue))
                        {
                            g.FillEllipse(pb, 27, 27, 10, 10);
                        }
                        break;

                    case "plan_edit":
                        DrawRoundedCard(g, 8, 12, 42, 42, lightGreen, green);
                        using (Pen pp = new Pen(orange, 6f))
                        {
                            pp.EndCap = LineCap.Triangle;
                            g.DrawLine(pp, 54, 10, 24, 40);
                        }
                        break;

                    case "plan_back":
                        using (Pen bp = new Pen(Color.FromArgb(185, 28, 28), 6f))
                        {
                            bp.StartCap = LineCap.ArrowAnchor;
                            g.DrawLine(bp, 12, 32, 52, 32);
                        }
                        break;

                    case "design_panel":
                        DrawRoundedCard(g, 6, 8, 52, 48, lightSlate, blue);
                        using (SolidBrush pb2 = new SolidBrush(blue))
                        {
                            g.FillRectangle(pb2, 38, 8, 20, 48);
                        }
                        using (Pen chk = new Pen(green, 5f))
                        {
                            g.DrawLines(chk, new Point[] { new Point(12, 32), new Point(21, 42), new Point(34, 22) });
                        }
                        break;

                    case "pause_refresh":
                        DrawRoundedCard(g, 8, 8, 48, 48, lightBlue, blue);
                        using (SolidBrush pauseBrush = new SolidBrush(blue))
                        {
                            g.FillRectangle(pauseBrush, 20, 18, 8, 28);
                            g.FillRectangle(pauseBrush, 36, 18, 8, 28);
                        }
                        break;

                    case "ai_assistant":
                        DrawRoundedCard(g, 8, 8, 48, 48, Color.FromArgb(237, 233, 254), Color.FromArgb(109, 40, 217));
                        DrawBadgeText(g, "AI", Color.FromArgb(109, 40, 217), 13, 17, 19f);
                        break;

                    case "ai_spark":
                        DrawRoundedCard(g, 8, 8, 48, 48, lightOrange, orange);
                        DrawBadgeText(g, "✦", orange, 16, 13, 24f);
                        break;

                    case "ai_formula":
                        DrawRoundedCard(g, 8, 8, 48, 48, lightGreen, green);
                        DrawBadgeText(g, "fx", green, 14, 15, 21f);
                        break;

                    case "ai_explain":
                        DrawSpeechBubble(g, 8, 10, 48, 38, lightBlue, blue);
                        DrawBadgeText(g, "fx", blue, 15, 13, 16f);
                        break;

                    case "ai_doctor":
                        DrawRoundedCard(g, 10, 10, 44, 44, Color.FromArgb(254, 226, 226), Color.FromArgb(185, 28, 28));
                        DrawBadgeText(g, "!✓", Color.FromArgb(185, 28, 28), 14, 17, 17f);
                        break;

                    case "cross_lookup":
                        DrawRoundedCard(g, 6, 12, 22, 38, lightBlue, blue);
                        DrawRoundedCard(g, 36, 12, 22, 38, lightGreen, green);
                        using (Pen lp2 = new Pen(orange, 4.5f))
                        {
                            lp2.EndCap = LineCap.ArrowAnchor;
                            g.DrawLine(lp2, 24, 31, 40, 31);
                        }
                        break;

                    case "cross_merge":
                        DrawRoundedCard(g, 6, 8, 20, 18, lightBlue, blue);
                        DrawRoundedCard(g, 6, 38, 20, 18, lightOrange, orange);
                        DrawRoundedCard(g, 36, 20, 22, 24, lightGreen, green);
                        using (Pen mp2 = new Pen(slate, 3.5f))
                        {
                            mp2.EndCap = LineCap.ArrowAnchor;
                            g.DrawLine(mp2, 26, 17, 36, 28);
                            g.DrawLine(mp2, 26, 47, 36, 36);
                        }
                        break;

                    case "cross_reconcile":
                        DrawRoundedCard(g, 8, 10, 48, 44, lightSlate, blue);
                        DrawBadgeText(g, "A≠B", orange, 9, 19, 14f);
                        break;

                    case "ai_clean":
                        DrawRoundedCard(g, 8, 10, 48, 44, lightGreen, green);
                        DrawBadgeText(g, "净", green, 16, 15, 21f);
                        break;

                    case "ai_extract":
                        DrawRoundedCard(g, 8, 10, 48, 44, lightBlue, blue);
                        DrawBadgeText(g, "A➔B", blue, 9, 19, 14f);
                        break;

                    case "ai_insight":
                        DrawRoundedCard(g, 8, 8, 48, 48, Color.FromArgb(237, 233, 254), Color.FromArgb(109, 40, 217));
                        using (SolidBrush b1 = new SolidBrush(blue)) g.FillRectangle(b1, 14, 34, 8, 16);
                        using (SolidBrush b2 = new SolidBrush(green)) g.FillRectangle(b2, 27, 24, 8, 26);
                        using (SolidBrush b3 = new SolidBrush(orange)) g.FillRectangle(b3, 40, 16, 8, 34);
                        break;

                    case "ai_chart":
                        DrawRoundedCard(g, 8, 10, 48, 44, lightBlue, blue);
                        using (SolidBrush c1 = new SolidBrush(blue)) g.FillRectangle(c1, 15, 32, 8, 16);
                        using (SolidBrush c2 = new SolidBrush(orange)) g.FillRectangle(c2, 28, 20, 8, 28);
                        using (SolidBrush c3 = new SolidBrush(green)) g.FillRectangle(c3, 41, 26, 8, 22);
                        break;

                    case "nav_reset_start":
                        DrawRoundedCard(g, 8, 10, 48, 44, lightBlue, blue);
                        DrawBadgeText(g, "|◄", blue, 14, 17, 18f);
                        break;

                    case "zero_suppress":
                        DrawRoundedCard(g, 8, 10, 48, 44, lightSlate, slate);
                        DrawBadgeText(g, "Ø0", orange, 13, 17, 18f);
                        break;

                    case "alert_lights":
                        DrawRoundedCard(g, 16, 6, 32, 52, Color.FromArgb(30, 41, 59), slate);
                        using (SolidBrush rB = new SolidBrush(Color.FromArgb(239, 68, 68))) g.FillEllipse(rB, 25, 11, 14, 14);
                        using (SolidBrush yB = new SolidBrush(Color.FromArgb(245, 158, 11))) g.FillEllipse(yB, 25, 26, 14, 14);
                        using (SolidBrush gB = new SolidBrush(Color.FromArgb(34, 197, 94))) g.FillEllipse(gB, 25, 41, 14, 14);
                        break;

                    case "report_jump":
                        DrawRoundedCard(g, 8, 10, 48, 44, lightGreen, green);
                        DrawBadgeText(g, "跳转", green, 9, 19, 14f);
                        break;

                    case "query_props":
                        DrawRoundedCard(g, 8, 10, 48, 44, lightBlue, blue);
                        DrawBadgeText(g, "i≡", blue, 16, 17, 18f);
                        break;

                    case "drill_detail":
                        DrawRoundedCard(g, 8, 10, 48, 44, lightOrange, orange);
                        DrawBadgeText(g, "穿透", orange, 9, 19, 14f);
                        break;

                    case "switch_view":
                        DrawRoundedCard(g, 8, 10, 48, 44, lightBlue, blue);
                        DrawBadgeText(g, "⇄表", blue, 10, 18, 15f);
                        break;

                    case "theme_blue":
                        DrawRoundedCard(g, 8, 10, 48, 44, lightBlue, blue);
                        using (SolidBrush sb = new SolidBrush(blue)) g.FillRectangle(sb, 14, 16, 36, 12);
                        break;

                    case "theme_green":
                        DrawRoundedCard(g, 8, 10, 48, 44, lightGreen, green);
                        using (SolidBrush sg = new SolidBrush(green)) g.FillRectangle(sg, 14, 16, 36, 12);
                        break;

                    case "theme_gray":
                        DrawRoundedCard(g, 8, 10, 48, 44, lightSlate, slate);
                        using (SolidBrush ss = new SolidBrush(slate)) g.FillRectangle(ss, 14, 16, 36, 12);
                        break;

                    case "freeze_panes":
                        DrawRoundedCard(g, 8, 10, 48, 44, lightBlue, blue);
                        using (SolidBrush fh = new SolidBrush(blue))
                        {
                            g.FillRectangle(fh, 8, 10, 48, 12);
                            g.FillRectangle(fh, 8, 10, 14, 44);
                        }
                        break;

                    case "unfreeze_panes":
                        DrawRoundedCard(g, 8, 10, 48, 44, lightSlate, slate);
                        DrawBadgeText(g, "解冻", slate, 9, 19, 14f);
                        break;

                    case "static_copy":
                        DrawRoundedCard(g, 8, 14, 38, 38, lightSlate, slate);
                        DrawRoundedCard(g, 18, 8, 38, 38, lightGreen, green);
                        break;

                    case "ai_agent_chat":
                        DrawRoundedCard(g, 6, 8, 52, 48, Color.FromArgb(237, 233, 254), Color.FromArgb(109, 40, 217));
                        DrawBadgeText(g, "Agent", Color.FromArgb(91, 33, 182), 8, 20, 12f);
                        break;

                    case "sql_step_debug":
                        DrawRoundedCard(g, 6, 8, 52, 48, Color.FromArgb(224, 242, 254), Color.FromArgb(2, 132, 199));
                        DrawBadgeText(g, "SQL✓", Color.FromArgb(3, 105, 161), 9, 19, 13f);
                        break;

                    case "ai_api_settings":
                        DrawRoundedCard(g, 8, 10, 48, 44, lightBlue, blue);
                        DrawBadgeText(g, "API", blue, 12, 18, 15f);
                        break;

                    default:
                        DrawRoundedCard(g, 10, 10, 44, 44, lightBlue, blue);
                        DrawBadgeText(g, "DP", blue, 14, 18, 17f);
                        break;
                }
            }

            Cache[iconId] = bmp;
            return bmp;
        }

        private static void DrawRoundedCard(Graphics g, int x, int y, int w, int h, Color fill, Color stroke)
        {
            using (SolidBrush b = new SolidBrush(fill))
            using (Pen p = new Pen(stroke, 3f))
            {
                g.FillRectangle(b, x, y, w, h);
                g.DrawRectangle(p, x, y, w, h);
            }
        }

        private static void DrawCube(Graphics g, int x, int y, int w, int h, Color fill, Color stroke)
        {
            Point top = new Point(x + w / 2, y);
            Point right = new Point(x + w, y + h / 3);
            Point bot = new Point(x + w / 2, y + h);
            Point left = new Point(x, y + h / 3);
            Point mid = new Point(x + w / 2, y + (h * 2) / 3);
            Point botRight = new Point(x + w, y + (h * 2) / 3 + 4);
            Point botLeft = new Point(x, y + (h * 2) / 3 + 4);

            using (SolidBrush b = new SolidBrush(fill))
            using (Pen p = new Pen(stroke, 2.8f))
            {
                Point[] hex = new Point[] { top, right, botRight, bot, botLeft, left };
                g.FillPolygon(b, hex);
                g.DrawPolygon(p, hex);
                g.DrawLine(p, left, mid);
                g.DrawLine(p, right, mid);
                g.DrawLine(p, mid, bot);
            }
        }

        private static void DrawSpeechBubble(Graphics g, int x, int y, int w, int h, Color fill, Color stroke)
        {
            Point[] pts = new Point[] {
                new Point(x, y),
                new Point(x + w, y),
                new Point(x + w, y + h),
                new Point(x + w / 2, y + h),
                new Point(x + w / 4, y + h + 10),
                new Point(x + w / 4, y + h),
                new Point(x, y + h)
            };
            using (SolidBrush b = new SolidBrush(fill))
            using (Pen p = new Pen(stroke, 3f))
            {
                g.FillPolygon(b, pts);
                g.DrawPolygon(p, pts);
            }
        }

        private static void DrawFloppy(Graphics g, int x, int y, int w, int h, Color mainColor)
        {
            using (SolidBrush b = new SolidBrush(mainColor))
            using (SolidBrush white = new SolidBrush(Color.White))
            {
                g.FillRectangle(b, x, y, w, h);
                g.FillRectangle(white, x + 7, y + 4, w - 14, h / 3);
                g.FillRectangle(white, x + 6, y + h / 2, w - 12, h / 2 - 4);
            }
        }

        private static void DrawBadgeText(Graphics g, string text, Color color, float x, float y, float ptSize)
        {
            using (Font f = new Font("Microsoft YaHei UI", ptSize, FontStyle.Bold, GraphicsUnit.Point))
            using (SolidBrush b = new SolidBrush(color))
            {
                g.DrawString(text, f, b, x, y);
            }
        }
    }
}
