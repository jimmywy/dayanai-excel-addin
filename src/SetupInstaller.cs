using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.IO.Compression;
using System.Reflection;
using System.Security.Principal;
using System.Windows.Forms;
using Microsoft.Win32;

namespace DataPrism.Installer
{
    public static class Program
    {
        public const string AddinProgId = "DataPrism.ExcelAddin";
        public const string AddinClsid = "{8F4E2D1A-9C3B-47E5-A6D2-1B8E7C9F3A52}";
        public const string AddinClass = "DataPrism.ExcelAddin.Connect";

        public const string TaskPaneProgId = "DataPrism.TaskPaneControl";
        public const string TaskPaneClsid = "{5D2A9B7E-41C8-4E63-9A15-7C3F8B2E6D41}";
        public const string TaskPaneClass = "DataPrism.ExcelAddin.TaskPaneHostShell";

        public const string AssemblyFullName = "DataPrism.ExcelAddin, Version=2.0.0.0, Culture=neutral, PublicKeyToken=null";

        [STAThread]
        public static int Main(string[] args)
        {
            bool silent = false;
            bool uninstall = false;
            bool closeExcel = false;

            if (args != null)
            {
                for (int i = 0; i < args.Length; i++)
                {
                    string a = (args[i] ?? "").Trim().ToLowerInvariant();
                    if (a == "--silent" || a == "/s" || a == "/quiet") silent = true;
                    if (a == "--uninstall" || a == "/u") uninstall = true;
                    if (a == "--close-excel") closeExcel = true;
                }
            }

            if (silent)
            {
                try
                {
                    if (closeExcel) KillRunningExcelProcesses();
                    if (uninstall)
                    {
                        PerformUninstall();
                        Console.WriteLine("[OK] DataPrism Excel Add-in uninstalled.");
                    }
                    else
                    {
                        string dir = PerformInstall();
                        Console.WriteLine("[OK] DataPrism Excel Add-in installed to: " + dir);
                    }
                    return 0;
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine("[ERROR] " + ex.Message);
                    return 1;
                }
            }

            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new InstallerMainForm(uninstall));
            return 0;
        }

        public static string GetInstallDir()
        {
            return Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                @"Programs\DataPrismExcelAddin"
            );
        }

        public static string DetectExcelExePath()
        {
            string[] candidates = new string[]
            {
                @"C:\Program Files\Microsoft Office\root\Office16\EXCEL.EXE",
                @"C:\Program Files (x86)\Microsoft Office\root\Office16\EXCEL.EXE",
                @"C:\Program Files\Microsoft Office\Office16\EXCEL.EXE",
                @"C:\Program Files (x86)\Microsoft Office\Office16\EXCEL.EXE",
                @"C:\Program Files\Microsoft Office\Office15\EXCEL.EXE",
                @"C:\Program Files (x86)\Microsoft Office\Office15\EXCEL.EXE"
            };
            for (int i = 0; i < candidates.Length; i++)
            {
                if (File.Exists(candidates[i])) return candidates[i];
            }
            try
            {
                using (RegistryKey k = Registry.LocalMachine.OpenSubKey(@"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\excel.exe"))
                {
                    if (k != null)
                    {
                        string v = Convert.ToString(k.GetValue(""));
                        if (!string.IsNullOrEmpty(v) && File.Exists(v)) return v;
                    }
                }
            }
            catch { }
            return null;
        }

        public static void KillRunningExcelProcesses()
        {
            Process[] procs = Process.GetProcessesByName("EXCEL");
            for (int i = 0; i < procs.Length; i++)
            {
                try
                {
                    procs[i].Kill();
                    procs[i].WaitForExit(3000);
                }
                catch { }
            }
        }

        private static void WriteFileRenameAsideIfLocked(string destPath, Stream sourceStream)
        {
            string dir = Path.GetDirectoryName(destPath);
            string baseName = Path.GetFileName(destPath);
            if (!string.IsNullOrEmpty(dir))
            {
                try
                {
                    foreach (string oldFile in Directory.GetFiles(dir, baseName + ".old.*"))
                    {
                        try { File.Delete(oldFile); } catch { }
                    }
                }
                catch { }
            }

            try
            {
                using (FileStream outFs = new FileStream(destPath, FileMode.Create, FileAccess.Write, FileShare.Read))
                {
                    sourceStream.CopyTo(outFs);
                    return;
                }
            }
            catch (IOException)
            {
                if (File.Exists(destPath))
                {
                    string asidePath = destPath + ".old." + DateTime.Now.Ticks;
                    File.Move(destPath, asidePath);
                    using (FileStream outFs = new FileStream(destPath, FileMode.Create, FileAccess.Write, FileShare.Read))
                    {
                        sourceStream.CopyTo(outFs);
                        return;
                    }
                }
                throw;
            }
        }

        public static string PerformInstall()
        {
            string installDir = GetInstallDir();
            if (!Directory.Exists(installDir)) Directory.CreateDirectory(installDir);

            // Remove any legacy encrypted vault or license files from previous builds
            string[] legacySecurityFiles = new string[] { "DataPrism.Core.vlt", "initial_license.lic", "DataPrism.Core.dll", "DataPrism.Core.pdb" };
            foreach (string legacyName in legacySecurityFiles)
            {
                try
                {
                    string legacyPath = Path.Combine(installDir, legacyName);
                    if (File.Exists(legacyPath)) File.Delete(legacyPath);
                }
                catch { }
            }
            try
            {
                string legacyUserLic = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    @"DatabaseAnalysisExcel\monthly_license_v2.lic"
                );
                if (File.Exists(legacyUserLic)) File.Delete(legacyUserLic);
            }
            catch { }

            // 1. Extract embedded payload.zip safely (rename-aside any DLL locked by running Excel)
            Assembly selfAsm = Assembly.GetExecutingAssembly();
            using (Stream resStream = selfAsm.GetManifestResourceStream("DataPrism.Payload.zip"))
            {
                if (resStream == null)
                    throw new InvalidOperationException("安装包内嵌组件资源 (DataPrism.Payload.zip) 缺失。");

                using (ZipArchive zip = new ZipArchive(resStream, ZipArchiveMode.Read))
                {
                    foreach (ZipArchiveEntry entry in zip.Entries)
                    {
                        if (string.IsNullOrEmpty(entry.Name)) continue;
                        string destPath = Path.Combine(installDir, entry.Name);
                        using (Stream inSt = entry.Open())
                        {
                            WriteFileRenameAsideIfLocked(destPath, inSt);
                        }
                    }
                }
            }

            // Copy self as Uninstaller
            try
            {
                string selfPath = selfAsm.Location;
                string uninstPath = Path.Combine(installDir, "Uninstall-DataPrism-ExcelAddin.exe");
                if (!string.Equals(Path.GetFullPath(selfPath), Path.GetFullPath(uninstPath), StringComparison.OrdinalIgnoreCase))
                {
                    File.Copy(selfPath, uninstPath, true);
                }
            }
            catch { }

            string dllPath = Path.Combine(installDir, "DataPrism.ExcelAddin.dll");
            string codeBaseUri = new Uri(dllPath).AbsoluteUri;
            string resolvedAsmName = AssemblyFullName;
            try
            {
                if (File.Exists(dllPath))
                {
                    resolvedAsmName = AssemblyName.GetAssemblyName(dllPath).FullName;
                }
            }
            catch { }

            // 2. Register COM classes in BOTH 64-bit and 32-bit HKCU\Software\Classes views (zero UAC required!)
            RegisterComInView(RegistryHive.CurrentUser, RegistryView.Registry64, codeBaseUri, resolvedAsmName);
            RegisterComInView(RegistryHive.CurrentUser, RegistryView.Registry32, codeBaseUri, resolvedAsmName);

            // If running elevated as Administrator, also register via RegAsm /codebase for machine-wide HKCR resolution
            if (IsAdministrator())
            {
                string winDir = Environment.GetFolderPath(Environment.SpecialFolder.Windows);
                RegisterComInView(RegistryHive.LocalMachine, RegistryView.Registry64, codeBaseUri, resolvedAsmName);
                RegisterComInView(RegistryHive.LocalMachine, RegistryView.Registry32, codeBaseUri, resolvedAsmName);
                RunRegAsmIfPresent(Path.Combine(winDir, @"Microsoft.NET\Framework64\v4.0.30319\RegAsm.exe"), dllPath, false);
                RunRegAsmIfPresent(Path.Combine(winDir, @"Microsoft.NET\Framework\v4.0.30319\RegAsm.exe"), dllPath, false);
            }

            // 3. Register Excel COM Add-in auto-load key (LoadBehavior = 3 -> Load immediately at Excel startup!)
            RegisterExcelAddinEntry(RegistryHive.CurrentUser, RegistryView.Registry64);
            RegisterExcelAddinEntry(RegistryHive.CurrentUser, RegistryView.Registry32);

            // 4. Clear any stale Excel Resiliency DisabledItems so Excel never suppresses startup
            ClearExcelDisabledItems();

            return installDir;
        }

        public static void PerformUninstall()
        {
            string installDir = GetInstallDir();
            string dllPath = Path.Combine(installDir, "DataPrism.ExcelAddin.dll");

            if (IsAdministrator() && File.Exists(dllPath))
            {
                string winDir = Environment.GetFolderPath(Environment.SpecialFolder.Windows);
                RunRegAsmIfPresent(Path.Combine(winDir, @"Microsoft.NET\Framework64\v4.0.30319\RegAsm.exe"), dllPath, true);
                RunRegAsmIfPresent(Path.Combine(winDir, @"Microsoft.NET\Framework\v4.0.30319\RegAsm.exe"), dllPath, true);
            }

            UnregisterComFromView(RegistryHive.CurrentUser, RegistryView.Registry64);
            UnregisterComFromView(RegistryHive.CurrentUser, RegistryView.Registry32);
            if (IsAdministrator())
            {
                UnregisterComFromView(RegistryHive.LocalMachine, RegistryView.Registry64);
                UnregisterComFromView(RegistryHive.LocalMachine, RegistryView.Registry32);
            }

            RemoveSubKeySafe(RegistryHive.CurrentUser, RegistryView.Registry64, @"Software\Microsoft\Office\Excel\Addins\" + AddinProgId);
            RemoveSubKeySafe(RegistryHive.CurrentUser, RegistryView.Registry32, @"Software\Microsoft\Office\Excel\Addins\" + AddinProgId);
        }

        private static void RegisterComInView(RegistryHive hive, RegistryView view, string codeBaseUri, string assemblyFullName)
        {
            RegisterSingleComClass(hive, view, AddinProgId, AddinClsid, AddinClass, codeBaseUri, assemblyFullName, false);
            RegisterSingleComClass(hive, view, TaskPaneProgId, TaskPaneClsid, TaskPaneClass, codeBaseUri, assemblyFullName, true);
        }

        private static void RegisterSingleComClass(
            RegistryHive hive,
            RegistryView view,
            string progId,
            string clsid,
            string fullClassName,
            string codeBaseUri,
            string assemblyFullName,
            bool isActiveXControl
        )
        {
            using (RegistryKey baseKey = RegistryKey.OpenBaseKey(hive, view))
            {
                using (RegistryKey pk = baseKey.CreateSubKey(@"Software\Classes\" + progId))
                {
                    pk.SetValue("", fullClassName);
                    using (RegistryKey ck = pk.CreateSubKey("CLSID"))
                    {
                        ck.SetValue("", clsid);
                    }
                }

                string clsidPath = @"Software\Classes\CLSID\" + clsid;
                using (RegistryKey gk = baseKey.CreateSubKey(clsidPath))
                {
                    gk.SetValue("", fullClassName);
                    using (RegistryKey ip = gk.CreateSubKey("InprocServer32"))
                    {
                        ip.SetValue("", "mscoree.dll");
                        ip.SetValue("ThreadingModel", "Both");
                        ip.SetValue("Class", fullClassName);
                        ip.SetValue("Assembly", string.IsNullOrEmpty(assemblyFullName) ? AssemblyFullName : assemblyFullName);
                        ip.SetValue("RuntimeVersion", "v4.0.30319");
                        ip.SetValue("CodeBase", codeBaseUri);

                        using (RegistryKey ver = ip.CreateSubKey("2.0.0.0"))
                        {
                            ver.SetValue("Class", fullClassName);
                            ver.SetValue("Assembly", AssemblyFullName);
                            ver.SetValue("RuntimeVersion", "v4.0.30319");
                            ver.SetValue("CodeBase", codeBaseUri);
                        }
                    }
                    using (RegistryKey pid = gk.CreateSubKey("ProgId"))
                    {
                        pid.SetValue("", progId);
                    }
                    using (RegistryKey cat = gk.CreateSubKey(@"Implemented Categories\{62C8FE65-4EBB-45e7-B440-6E39B2CDBF29}"))
                    {
                    }
                    if (isActiveXControl)
                    {
                        // Essential for Office ICTPFactory.CreateCTP to recognize managed UserControl!
                        using (RegistryKey ctrlKey = gk.CreateSubKey("Control")) { }
                        using (RegistryKey progKey = gk.CreateSubKey("Programmable")) { }
                    }
                }
            }
        }

        private static void RegisterExcelAddinEntry(RegistryHive hive, RegistryView view)
        {
            using (RegistryKey baseKey = RegistryKey.OpenBaseKey(hive, view))
            using (RegistryKey ak = baseKey.CreateSubKey(@"Software\Microsoft\Office\Excel\Addins\" + AddinProgId))
            {
                ak.SetValue("FriendlyName", "大岩AI (DataPrism) · Excel 智能助手与数据核对插件", RegistryValueKind.String);
                ak.SetValue("Description", "AI 驱动表格处理、SQL 逐环节定位核对与常用报表工具一体化原生 Excel 插件", RegistryValueKind.String);
                ak.SetValue("LoadBehavior", 3, RegistryValueKind.DWord);
                ak.SetValue("CommandLineSafe", 1, RegistryValueKind.DWord);
            }
        }

        private static void UnregisterComFromView(RegistryHive hive, RegistryView view)
        {
            RemoveSubKeySafe(hive, view, @"Software\Classes\" + AddinProgId);
            RemoveSubKeySafe(hive, view, @"Software\Classes\CLSID\" + AddinClsid);
            RemoveSubKeySafe(hive, view, @"Software\Classes\" + TaskPaneProgId);
            RemoveSubKeySafe(hive, view, @"Software\Classes\CLSID\" + TaskPaneClsid);
        }

        private static void RemoveSubKeySafe(RegistryHive hive, RegistryView view, string subPath)
        {
            try
            {
                using (RegistryKey baseKey = RegistryKey.OpenBaseKey(hive, view))
                {
                    baseKey.DeleteSubKeyTree(subPath, false);
                }
            }
            catch { }
        }

        private static void ClearExcelDisabledItems()
        {
            string[] vers = new string[] { "16.0", "15.0", "14.0" };
            for (int i = 0; i < vers.Length; i++)
            {
                try
                {
                    using (RegistryKey rk = Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Office\" + vers[i] + @"\Excel\Resiliency\DisabledItems", true))
                    {
                        if (rk == null) continue;
                        string[] names = rk.GetValueNames();
                        for (int n = 0; n < names.Length; n++)
                        {
                            byte[] raw = rk.GetValue(names[n]) as byte[];
                            if (raw != null)
                            {
                                string decoded = System.Text.Encoding.Unicode.GetString(raw);
                                if (decoded.IndexOf("DataPrism", StringComparison.OrdinalIgnoreCase) >= 0)
                                {
                                    rk.DeleteValue(names[n], false);
                                }
                            }
                        }
                    }
                }
                catch { }
            }
        }

        private static void RunRegAsmIfPresent(string regAsmPath, string dllPath, bool unregister)
        {
            if (!File.Exists(regAsmPath)) return;
            try
            {
                ProcessStartInfo psi = new ProcessStartInfo
                {
                    FileName = regAsmPath,
                    Arguments = unregister ? ("/u \"" + dllPath + "\" /silent") : ("\"" + dllPath + "\" /codebase /silent"),
                    CreateNoWindow = true,
                    UseShellExecute = false
                };
                using (Process p = Process.Start(psi))
                {
                    if (p != null) p.WaitForExit(8000);
                }
            }
            catch { }
        }

        private static bool IsAdministrator()
        {
            try
            {
                WindowsIdentity id = WindowsIdentity.GetCurrent();
                WindowsPrincipal pr = new WindowsPrincipal(id);
                return pr.IsInRole(WindowsBuiltInRole.Administrator);
            }
            catch
            {
                return false;
            }
        }
    }

    public class InstallerMainForm : Form
    {
        private CheckBox _chkLaunchExcel;
        private Label _lblStatus;
        private Button _btnInstall;
        private Button _btnUninstall;

        public InstallerMainForm(bool startInUninstallMode)
        {
            this.Text = "大岩AI (DataPrism) — Excel 智能助手与数据核对插件安装向导";
            this.Width = 560;
            this.Height = 420;
            this.StartPosition = FormStartPosition.CenterScreen;
            this.FormBorderStyle = FormBorderStyle.FixedDialog;
            this.MaximizeBox = false;
            this.Font = new Font("Microsoft YaHei UI", 9.5f);
            this.BackColor = Color.White;

            Panel banner = new Panel
            {
                Dock = DockStyle.Top,
                Height = 76,
                BackColor = Color.FromArgb(24, 90, 189),
                Padding = new Padding(20, 14, 20, 12)
            };
            Label title = new Label
            {
                Text = "大岩AI · Excel 智能办公与 SQL 核对插件 (v2.0 原生版)",
                ForeColor = Color.White,
                Font = new Font("Microsoft YaHei UI", 13f, FontStyle.Bold),
                AutoSize = true,
                Location = new Point(18, 13)
            };
            Label sub = new Label
            {
                Text = "安装后直接显示在 Excel 顶部功能区选项卡，无需打开浏览器或手工挂载共享目录",
                ForeColor = Color.FromArgb(219, 234, 254),
                Font = new Font("Microsoft YaHei UI", 9f),
                AutoSize = true,
                Location = new Point(20, 44)
            };
            banner.Controls.Add(title);
            banner.Controls.Add(sub);

            string excelExe = Program.DetectExcelExePath();
            Label lblEnv = new Label
            {
                Left = 22,
                Top = 92,
                Width = 500,
                Height = 24,
                ForeColor = excelExe != null ? Color.FromArgb(16, 124, 65) : Color.FromArgb(180, 83, 9),
                Font = new Font("Microsoft YaHei UI", 9f, FontStyle.Bold),
                Text = excelExe != null
                    ? ("✓ 已检测到本机 Excel：" + excelExe)
                    : "⚠ 未检测到默认路径下的 EXCEL.EXE（仍可预注册插件项）"
            };

            GroupBox grpFeatures = new GroupBox
            {
                Text = "安装后将在 Excel 顶部自动新增【数棱智析】、【数棱设计】与【大岩AI】三大原生选项卡",
                Left = 22,
                Top = 122,
                Width = 500,
                Height = 148
            };
            Label featList = new Label
            {
                Left = 14,
                Top = 24,
                Width = 472,
                Height = 114,
                ForeColor = Color.FromArgb(51, 65, 85),
                Font = new Font("Microsoft YaHei UI", 8.8f),
                Text = "• 【数据源 / 全量回退】：一键载入预算模型、清洗脏格式台账、原生直连 MySQL、全操作撤销/重做\r\n" +
                       "• 【多维透视 / 字段开关】：行列自由拖拽交叉分析、成员/TopN过滤、计算列、字段描述一键总开关\r\n" +
                       "• 【大岩AI Agent】：Gemini 智能体自然语言操控 Excel 格式/公式/跨表合并对账、SQL 逐位核对与 MySQL 查询\r\n" +
                       "• 【设计面板 & 右键菜单】：导入数据自动展开右侧多维设计面板 + 单元格右键【数棱智析】菜单"
            };
            grpFeatures.Controls.Add(featList);

            _chkLaunchExcel = new CheckBox
            {
                Text = "安装完成后立即打开 Microsoft Excel 查看顶部【大岩AI】等选项卡",
                Left = 24,
                Top = 282,
                Width = 480,
                Checked = !startInUninstallMode && excelExe != null
            };

            _lblStatus = new Label
            {
                Left = 24,
                Top = 312,
                Width = 496,
                Height = 22,
                ForeColor = Color.FromArgb(24, 90, 189),
                Text = "准备就绪，点击“一键安装到 Excel”即可完成自动注册。"
            };

            _btnInstall = new Button
            {
                Text = "一键安装到 Excel",
                Left = 220,
                Top = 340,
                Width = 150,
                Height = 34,
                BackColor = Color.FromArgb(16, 124, 65),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Microsoft YaHei UI", 9.5f, FontStyle.Bold)
            };
            _btnInstall.Click += OnClickInstall;

            _btnUninstall = new Button
            {
                Text = "卸载插件",
                Left = 378,
                Top = 340,
                Width = 80,
                Height = 34
            };
            _btnUninstall.Click += OnClickUninstall;

            Button btnClose = new Button
            {
                Text = "关闭",
                Left = 464,
                Top = 340,
                Width = 58,
                Height = 34
            };
            btnClose.Click += delegate { this.Close(); };

            this.Controls.AddRange(new Control[]
            {
                banner, lblEnv, grpFeatures, _chkLaunchExcel, _lblStatus, _btnInstall, _btnUninstall, btnClose
            });
        }

        private void OnClickInstall(object sender, EventArgs e)
        {
            Process[] running = Process.GetProcessesByName("EXCEL");
            if (running.Length > 0)
            {
                DialogResult dr = MessageBox.Show(
                    this,
                    "检测到 Microsoft Excel 正在运行。\r\n为确保新插件立即生效，是否自动关闭当前 Excel 进程后继续安装？（建议先保存未保存的工作簿）",
                    "Excel 正在运行",
                    MessageBoxButtons.YesNoCancel,
                    MessageBoxIcon.Question
                );
                if (dr == DialogResult.Cancel) return;
                if (dr == DialogResult.Yes) Program.KillRunningExcelProcesses();
            }

            _btnInstall.Enabled = false;
            try
            {
                string dir = Program.PerformInstall();
                _lblStatus.ForeColor = Color.FromArgb(16, 124, 65);
                _lblStatus.Text = "✓ 安装成功！安装目录：" + dir;

                if (_chkLaunchExcel.Checked)
                {
                    string exe = Program.DetectExcelExePath();
                    if (!string.IsNullOrEmpty(exe) && File.Exists(exe))
                    {
                        Process.Start(exe);
                    }
                }
                MessageBox.Show(
                    this,
                    "数棱智析 DataPrism 原生插件已成功安装到 Microsoft Excel！\r\n\r\n打开任意 Excel 工作簿，即可在顶部菜单栏看到【数棱智析】、【数棱设计】与【大岩AI】三大选项卡。",
                    "安装完成",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information
                );
            }
            catch (Exception ex)
            {
                _lblStatus.ForeColor = Color.FromArgb(185, 28, 28);
                _lblStatus.Text = "安装失败：" + ex.Message;
                MessageBox.Show(this, ex.ToString(), "安装错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                _btnInstall.Enabled = true;
            }
        }

        private void OnClickUninstall(object sender, EventArgs e)
        {
            Process[] running = Process.GetProcessesByName("EXCEL");
            if (running.Length > 0)
            {
                DialogResult dr = MessageBox.Show(
                    this,
                    "检测到 Microsoft Excel 正在运行。\r\n是否先关闭正在运行的 Excel 再卸载？\r\n（选择“否”将直接清理插件注册表而不关闭您打开的 Excel）",
                    "卸载确认",
                    MessageBoxButtons.YesNoCancel,
                    MessageBoxIcon.Question
                );
                if (dr == DialogResult.Cancel) return;
                if (dr == DialogResult.Yes) Program.KillRunningExcelProcesses();
            }
            Program.PerformUninstall();
            _lblStatus.ForeColor = Color.FromArgb(71, 85, 105);
            _lblStatus.Text = "已从 Excel 移除数棱智析插件注册项。";
            MessageBox.Show(this, "已成功卸载数棱智析 Excel 插件。", "卸载完成", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
    }
}
