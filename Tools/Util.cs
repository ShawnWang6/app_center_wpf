using CtrlCenter.AppRptModel;
using CtrlCenter.DataModel;
using CtrlCenter.Storage;
using DocumentFormat.OpenXml.Drawing.Diagrams;
using DocumentFormat.OpenXml.Office2013.Excel;
using DocumentFormat.OpenXml.Spreadsheet;
using Microsoft.Win32;
using Serilog;
using System.Collections.Generic;
using System.ComponentModel;
//using System.Data;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Management;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Text.RegularExpressions;

namespace CtrlCenter.Tools
{
    public static class Util
    {
        public static class ExcelNameBuilder
        {
            // 模板可来自配置文件、数据库或用户输入
            // 例如："{SwitchNo}_{Time}_{ID}"
            public static string Build(string template, string switchNo, DateTime time,
                                       long id, string timeFormat = "yyyyMMddHHmmss")
            {
                var safeSwitchNo = Sanitize(switchNo);
                var fileName = template
                    .Replace("{SwitchNo}", safeSwitchNo)
                    .Replace("{Time}", time.ToString(timeFormat))
                    .Replace("{Id}", id.ToString());
                return Sanitize(fileName);
            }

            // 清理文件名非法字符
            private static string Sanitize(string s)
            {
                if (string.IsNullOrEmpty(s)) return string.Empty;
                var invalid = Path.GetInvalidFileNameChars();
                return string.Concat(s.Where(c => !invalid.Contains(c)));
            }
        }

        public static readonly Encoding GbkEncoding = Encoding.GetEncoding("GBK");

        public static readonly JsonSerializerOptions JsonSerOpts = new JsonSerializerOptions
        {
            Converters = { new EnumDictionaryJsonConverter<AppType, RptFile>() },
            //PropertyNamingPolicy = JsonNamingPolicy.CamelCase
            WriteIndented = false            
        };

        public static IDictionary<AppType, RptFile> ParseRptHisJson(string json)
        {
            // 反序列化
            return JsonSerializer.Deserialize<Dictionary<AppType, RptFile>>(json, JsonSerOpts);
        }

        public static string RptFilesToJson(IDictionary<AppType, RptFile> files)
        {
            // 反序列化
            return JsonSerializer.Serialize(files, JsonSerOpts);
        }


        public static (string, string) GetTxtAndNoFromZkc(string filePath, AppSetting setting)
        {
            var json = File.ReadAllText(filePath);
            var data = JsonSerializer.Deserialize<ZkcRptSwitchNoModel>(json);
            return (json, data?.RptCfg?.SwitchNo);
        }
        public static (string, string) GetTxtAndNoFromLrt(string filePath, AppSetting setting)
        {
            var json = File.ReadAllText(filePath);
            var data = JsonSerializer.Deserialize<LrtRptSwitchNoModel>(json);
            return (json, data?.DevId);
        }
        public static (string/*content*/, string/*switchNo*/) GetTxtAndNoFromHvc(string filePath, AppSetting setting)
        {
            // Handle CSV file (app3)      
            var lines = File.ReadAllLines(filePath, GbkEncoding);
            if (lines.Length > 0)
            {
                var (tokens, switchNo) = PickHvcTokensFromLine(lines[0], setting);
                if (switchNo == null || tokens.Length < 6)
                {
                    return (null, null);
                }
                return (lines[0], switchNo);
            }
            return (null, null);
        }

        /// <summary>
        /// 读取指定 app 同路径下的 ini 文件配置项
        /// </summary>
        /// <param name="appPath">app 完整路径，如 c:\a\b\app.exe</param>
        /// <param name="iniName">ini 文件名，如 app.ini</param>
        /// <param name="section">节名，如 "Settings"</param>
        /// <param name="key">键名，如 "UserName"</param>
        /// <returns>值；找不到返回 null</returns>
        public static string? ReadAppProfileKey(string appPath, string iniName, string section, string key)
        {
            try 
            {
                if (string.IsNullOrWhiteSpace(appPath))
                    throw new ArgumentException("appPath 不能为空", nameof(appPath));
                if (string.IsNullOrWhiteSpace(iniName))
                    throw new ArgumentException("iniName 不能为空", nameof(iniName));

                // 1. 取 app 所在目录，拼接 ini 完整路径
                string? appDir = Path.GetDirectoryName(Path.GetFullPath(appPath));
                if (string.IsNullOrEmpty(appDir))
                    return null;

                string iniFullPath = Path.Combine(appDir, iniName);
                if (!File.Exists(iniFullPath))
                    return null;

                string? currentSection = null;
                bool sectionFound = false;

                // 2. 用 GBK 编码读取（注意：需要 CodePagesEncodingProvider）
                var lines = File.ReadAllLines(iniFullPath, GbkEncoding);
                foreach (string line in lines)
                {
                    string trimmed = line.Trim();

                    // 跳过空行和注释
                    if (trimmed.Length == 0) continue;
                    if (trimmed.StartsWith(";") || trimmed.StartsWith("#")) continue;

                    // section 行：[SectionName]
                    if (trimmed.StartsWith("[") && trimmed.EndsWith("]"))
                    {
                        currentSection = trimmed.Substring(1, trimmed.Length - 2).Trim();
                        sectionFound = string.Equals(currentSection, section, StringComparison.OrdinalIgnoreCase);
                        continue;
                    }

                    // 只在目标 section 内匹配 key
                    if (!sectionFound) continue;

                    int eqIndex = trimmed.IndexOf('=');
                    if (eqIndex <= 0) continue;

                    string lineKey = trimmed.Substring(0, eqIndex).Trim();
                    if (!string.Equals(lineKey, key, StringComparison.OrdinalIgnoreCase))
                        continue;

                    string value = trimmed.Substring(eqIndex + 1).Trim();

                    // 去掉可能的引号包裹
                    if (value.Length >= 2 &&
                        ((value[0] == '"' && value[^1] == '"') || (value[0] == '\'' && value[^1] == '\'')))
                    {
                        value = value.Substring(1, value.Length - 2);
                    }

                    return value;
                }
            }
            catch(Exception ex)
            {                
            }
            return null;
        }


        public static SwitchHisEntity BuildSwitchHisEntity(IDictionary<AppType, RptFile> rpts, string switchNo)
        {
            var (minTime, maxTime) = rpts.Values.Aggregate(
                (Min: long.MaxValue, Max: long.MinValue),
                (acc, f) => (
                Min: f.TimeStamp < acc.Min ? f.TimeStamp : acc.Min,
                Max: f.TimeStamp > acc.Max ? f.TimeStamp : acc.Max
                )
            );
            return new SwitchHisEntity
            {
                SwitchNo = switchNo,
                MinTime = ParseYyMmDdHhMmSs(minTime),
                MaxTime = ParseYyMmDdHhMmSs(maxTime),
                RptJson = JsonSerializer.Serialize(rpts)
            };
        }

        public static void SimLrtReport(string folder, string switchNo)
        {
            var now = DateTime.Now;
            var testTime = now.ToString("yyyy-MM-dd HH:mm:ss");
            var model = new LrtRptModel
            {
                Beizhu = "0916",
                DevId = switchNo,
                I = "12.0A",
                IOk = "不合格",
                LogTime = testTime,
                Model = "",
                Project = "",
                Ra = "11.00μΩ",
                RaOk = "合格",
                RangeI = "[1, 11]",
                RangeR = "[2, 22]",
                Rb = "11.00μΩ",
                RbOk = "合格",
                Rc = "11.00μΩ",
                RcOk = "合格",
                Temp = "3.7℃",
                TestTime = testTime,
                Tester = ""
            };
            var json = JsonSerializer.Serialize(model);
            File.WriteAllText(Path.Combine(folder, $"{now.ToString("yyMMddHHmmss")}_ir_{switchNo}.rpt"), json);
        }
        public static void SimHvcReport(string folder, string switchNo)
        {
            var now = DateTime.Now;
            var testTime = now.ToString("yyyy-MM-dd HH:mm:ss");
            //8888,112,0.001 mA,0.052 mA,14.8 GΩ,OK
            var model = new HvcRptModel
            {
                TestTime = testTime,
                SwitchNo = switchNo,
                Dc = "0.001 mA",
                Ac = "0.052 mA",
                InsRes = "14.8 GΩ",
                Result = "OK"
            };
            var line = $"{model.SwitchNo},{model.SwitchNo},{model.Dc},{model.Ac},{model.InsRes},{model.Result}";            
            File.WriteAllText(Path.Combine(folder, $"{now.ToString("yyMMddHHmmss")}.csv"), line, GbkEncoding);
        }

        public static void SimZkcReport(string folder, string switchNo)
        {
            var now = DateTime.Now;
            var testTime = now.ToString("yyyy-MM-dd HH:mm:ss");            
            var templJson = File.ReadAllText(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "zkcrpt.dat"));
            var model = JsonSerializer.Deserialize<ZkcAtRptModel>(templJson);
            model.TestTime = testTime;
            model.RptCfg.SwitchNo = switchNo;
            var json = JsonSerializer.Serialize(model);
            File.WriteAllText(Path.Combine(folder, $"{now.ToString("yyMMddHHmmss")}_zkc.rpt"), json);
        }

        public static AppSetting LoadAppSetting()
        {
            try
            {
                var file = File.ReadAllText(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "appsettings.json"));
                var setting = JsonSerializer.Deserialize<AppSetting>(file);
                setting.Debug = null;
                return setting;
            }
            catch
            {
                return new AppSetting();
            }
        }
        public static string GetAppFileVersion(AppModel app)
        {            
            try
            {
                if (string.IsNullOrEmpty(app.FullName))
                {
                    return app.Type == AppType.HVC ? "未指定" : "未安装";
                }
                if (!File.Exists(app.FullName))
                {
                    return app.Type == AppType.HVC ? "被删除" : "被删除";
                }
                FileVersionInfo info = FileVersionInfo.GetVersionInfo(app.FullName);
                //Major.Minor.Build.Revision
                string version = info.FileVersion;      // 文件版本
                var result = $"V{version}";
                if (app.Type == AppType.ZKC)
                {
                    //3.1.6
                    var support = info.FileMajorPart > 3 ||
                                  (info.FileMajorPart == 3 && info.FileMinorPart > 1) ||
                                  (info.FileMajorPart == 3 && info.FileMinorPart == 1 && info.FileBuildPart >= 6);
                    return support ? string.Empty : $"{result} 不支持";
                }
                if (app.Type == AppType.LRT)
                {
                    //2.1.1
                    var support = info.FileMajorPart > 2 ||
                                  (info.FileMajorPart == 2 && info.FileMinorPart > 1) ||
                                  (info.FileMajorPart == 2 && info.FileMinorPart == 1 && info.FileBuildPart >= 1);
                    return support ? string.Empty : $"{result} 不支持";
                }
                return string.Empty;
                //string productVersion = fileVersionInfo.ProductVersion; // 产品版本
                //string assemblyVersion = fileVersionInfo.FileVersion;   // 有时相同
            }
            catch (Exception ex)
            {
                return ex.Message;
            }
        }
        public static void SaveAppSetting(AppSetting appSetting)
        {
            try
            {
                var json = JsonSerializer.Serialize(appSetting);
                var file = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "appsettings.json");
                File.WriteAllText(file, json, Encoding.UTF8);
            }
            catch
            {
                
            }
        }

        static string PickSwitchNoFromXjBarcode(string input, AppSetting setting)
        {
            int suffixLen = 12;
            string pattern = pattern = @"ID[：:]\s*([A-Za-z0-9]+)";
            //类型：DLQ，厂商：珠海许继电气有限公司，型号：DLQ-23-HW，ID：DLQ0E0A01001202609210066，生产
            //日期：2026年09月21日
            try
            {
                Match m = Regex.Match(input, pattern);
                if (m.Success)
                {
                    string no = m.Groups[1].Value;
                    return no.Length < suffixLen ? no : no.Substring(no.Length - suffixLen);
                }
            }
            catch (Exception)
            {

            }
            return null;
        }
        public static (string[]/*tokens*/, string/*swithNo*/) PickHvcTokensFromLine(string line, AppSetting setting)
        {
            var tokens = line.Split(',');
            if (tokens.Length < 6)
            {
                return (tokens, null);
            }
            int tokenBase = tokens.Length - 5;
            var switchNo = PickSwitchNoFromXjBarcode(tokens[tokenBase + 0], setting);
            if (string.IsNullOrEmpty(switchNo))
            {
                switchNo = tokens[tokenBase + 0];
            }
            return (tokens, switchNo);
        }
        public static T BuildExcelRptModel<T>(RptFile file, AppSetting setting) where T : class
        {
            T result = default;
            if (file.FileType == AppType.HVC)
            {
                var (tokens, switchNo) = PickHvcTokensFromLine(file.Content, setting);
                if (switchNo == null || tokens.Length < 6)
                {
                    return result;
                }
                int tokenBase = tokens.Length  - 5;
                result = new HvcRptModel
                {
                    TestTime = ParseYyMmDdHhMmSs(file.TimeStamp).ToString("yyyy-MM-dd HH:mm:ss"),
                    SwitchNo = switchNo,
                    Dc = tokens[tokenBase + 1],
                    Ac = tokens[tokenBase + 2],
                    InsRes = tokens[tokenBase + 3],
                    Result = tokens[tokenBase + 4],
                } as T;
            }
            else
            {
                result = JsonSerializer.Deserialize<T>(file.Content);
            }
            return result;
        }

        public static bool StartApp(string appFullName)
        {
            var startInfo = new ProcessStartInfo
            {
                UseShellExecute = true,
                WorkingDirectory = Path.GetDirectoryName(appFullName),
                FileName = appFullName,
                Verb = "runas"
            };

            try
            {
                using (Process.Start(startInfo)) { }
                return true;
            }
            catch (Exception ex)
            {
                System.Windows.MessageBox.Show($"启动失败: {ex.Message}");
            }

            return false;
        }
        public static long GetAllowRptTimestamp(long spanSec)
        {
            return long.Parse((DateTime.Now - TimeSpan.FromSeconds(spanSec)).ToString("yyMMddHHmmss"));
        }
        public static DateTime ParseYyMmDdHhMmSs(long input)
        { 
            DateTime result = DateTime.Now;
            if (DateTime.TryParseExact($"{input}", "yyMMddHHmmss",
                CultureInfo.InvariantCulture, DateTimeStyles.None, out result))
            {
                Console.WriteLine($"解析成功: {result}");
            }
            return result;
        }

        public static IEnumerable<string> FindFilesEnumerable(string rootPath, string searchPattern)
        {
            var queue = new Queue<string>();
            queue.Enqueue(rootPath);

            while (queue.Count > 0)
            {
                string currentDir = queue.Dequeue();
                string[] subDirs;

                try
                {
                    subDirs = Directory.GetDirectories(currentDir);
                }
                catch (UnauthorizedAccessException)
                {
                    continue;
                }

                foreach (string subDir in subDirs)
                {
                    queue.Enqueue(subDir);
                }

                IEnumerable<string> files = null;
                try
                {
                    files = Directory.EnumerateFiles(currentDir, searchPattern);
                }
                catch (UnauthorizedAccessException)
                {
                    continue;
                }

                if (files != null)
                {
                    foreach (string file in files)
                    {
                        yield return file;
                    }
                }
            }
        }

        public static RegistryView GetTargetView()
        {
            return Environment.Is64BitOperatingSystem ? RegistryView.Registry64 : RegistryView.Registry32;
        }

        public static void SaveAppPath(string name, string path)
        {
            RegistryView targetView = GetTargetView();
            using (var baseKey = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, targetView))
            {
                using (RegistryKey subKey = baseKey.CreateSubKey(AppRegKey))
                {
                    subKey?.SetValue(name, path, RegistryValueKind.String);
                }
            }
        }

        public static string LoadAppPath(string name)
        {
            string path = string.Empty;
            RegistryView targetView = GetTargetView();
            using (var baseKey = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, targetView))
            {
                using (RegistryKey subKey = baseKey.OpenSubKey(AppRegKey))
                {
                    return subKey?.GetValue(name) as string;
                }
            }
        }
        public static readonly string AppRegKey = @"SOFTWARE\ZhengGuan\ReportMaker";
        public static int AppRegGetInt(string key, int valueDefault)
        {
            string path = string.Empty;
            RegistryView targetView = GetTargetView();
            using var baseKey = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, targetView);
            using RegistryKey subKey = baseKey.OpenSubKey(AppRegKey);
            var value = subKey.GetValue(key);
            if (subKey == null) { return valueDefault; }            
            int result = valueDefault;
            if (int.TryParse($"{value}", out result))
            {
                //TODO log more
            }
            return result;
        }
        public static bool AppRegSetInt(string name, int value)
        {
            RegistryView targetView = GetTargetView();
            using var baseKey = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, targetView);
            using RegistryKey subKey = baseKey.CreateSubKey(AppRegKey);
            if (subKey == null) { return false; }
            subKey.SetValue(name, value, RegistryValueKind.DWord);
            return true;
        }
        // 泛型读取方法
        public static T AppRegGet<T>(string key, T valueDefault)
        {
            RegistryView targetView = GetTargetView();
            using var baseKey = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, targetView);
            using RegistryKey subKey = baseKey.CreateSubKey(AppRegKey);
            if (subKey == null) { return valueDefault; }
            object rawValue = subKey.GetValue(key);
            if (rawValue == null) { return valueDefault; }
            return ConvertValue(rawValue, valueDefault);
        }

        // 泛型写入方法
        public static bool AppRegSet<T>(string name, T value)
        {
            RegistryView targetView = GetTargetView();
            using var baseKey = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, targetView);
            using RegistryKey subKey = baseKey.CreateSubKey(AppRegKey);
            if (subKey == null) { return false; }

            RegistryValueKind kind = GetRegistryValueKind(value);
            subKey.SetValue(name, value, kind);
            return true;
        }

        // 获取 RegistryValueKind
        private static RegistryValueKind GetRegistryValueKind<T>(T value)
        {
            Type type = typeof(T);

            if (type == typeof(int))
                return RegistryValueKind.DWord;
            else if (type == typeof(long))
                return RegistryValueKind.QWord;
            else if (type == typeof(string))
                return RegistryValueKind.String;
            else
                throw new NotSupportedException($"Type {type.Name} is not supported");
        }
        private static T ConvertValue<T>(object rawValue, T defaultValue)
        {
            try
            {
                return (T)Convert.ChangeType(rawValue, typeof(T));
            }
            catch
            {
                return defaultValue;
            }
        }

        public static Process GetProcess(EventArrivedEventArgs e)
        {
            try
            {
                uint processId = (uint)e.NewEvent.Properties["ProcessID"].Value;
                var proc = Process.GetProcessById((int)processId);
                return proc;
            }
            catch
            {
                return null;
            }
        }

        public static bool IsProcessRunning(string path)
        {
            string targetPath = Path.GetFullPath(path).ToLowerInvariant();
            return Process.GetProcesses().Where(p =>
            {
                try
                {
                    string processPath = p.MainModule?.FileName;
                    if (string.IsNullOrEmpty(processPath)) return false;

                    processPath = Path.GetFullPath(processPath).ToLowerInvariant();
                    return processPath == targetPath;
                }
                catch (Exception ex) when (ex is Win32Exception || ex is InvalidOperationException)
                {
                    return false;
                }
            }).Any();
        }

        public static string GetProcessPathByWMI(int processId)
        {
            try
            {
                string query = $"SELECT ExecutablePath FROM Win32_Process WHERE ProcessId = {processId}";

                using (ManagementObjectSearcher searcher = new ManagementObjectSearcher(query))
                using (ManagementObjectCollection processes = searcher.Get())
                {
                    foreach (ManagementObject process in processes)
                    {
                        string path = process["ExecutablePath"]?.ToString();
                        if (!string.IsNullOrEmpty(path))
                            return path;
                    }
                }
            }
            catch (Exception ex)
            {
                Log.Error($"WMI查询进程 {processId} 路径失败: {ex.Message}");
            }

            return null;
        }

        public static Process GetProcess(string path, bool excludeSelf = false)
        {
            var process_name = Path.GetFileNameWithoutExtension(path);

            int selfProId = -1;
            using (var self = Process.GetCurrentProcess())
            {
                selfProId = self.Id;
            }

            string targetPath = Path.GetFullPath(path).ToLowerInvariant();
            DateTime from = DateTime.Now;
            var processes = Process.GetProcesses();
            Log.Debug($"GetProcesses consum {(DateTime.Now - from).TotalSeconds}");
            var ret = Process.GetProcesses().FirstOrDefault(p =>
            {
                try
                {
                    if (selfProId == p.Id)
                    {
                        return false;
                    }
                    if (!process_name.Equals(p.ProcessName, StringComparison.OrdinalIgnoreCase))
                    {
                        return false;
                    }
                    string processPath = p.MainModule?.FileName;
                    if (string.IsNullOrEmpty(processPath)) return false;

                    processPath = Path.GetFullPath(processPath).ToLowerInvariant();
                    return processPath == targetPath;
                }
                catch (Exception ex) when (ex is Win32Exception || ex is InvalidOperationException)
                {
                    return false;
                }
            });
            foreach (var p in processes)
            {
                if (!p.Equals(ret)) p.Dispose();
            }
            return ret;
        }

        public static bool TryGetInstallLocationByGuid(string guid, out string installLocation)
        {
            installLocation = null;
            if (!guid.StartsWith("{"))
                guid = "{" + guid + "}";

            string[] uninstallRoots = new[]
            {
                @"SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall",                
                @"SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall"
            };

            foreach (string root in uninstallRoots)
            {
                using (var key = Registry.LocalMachine.OpenSubKey(root))
                {
                    if (key != null)
                    {
                        using (var subKey = key.OpenSubKey(guid))
                        {
                            if (subKey != null)
                            {
                                installLocation = subKey.GetValue("InstallLocation") as string;
                                if (string.IsNullOrEmpty(installLocation))
                                {
                                    string displayIcon = subKey.GetValue("DisplayIcon") as string;
                                    if (!string.IsNullOrEmpty(displayIcon))
                                        installLocation = Path.GetDirectoryName(displayIcon);
                                }
                                return true;
                            }
                        }
                    }
                }
            }

            using (RegistryKey key = Registry.CurrentUser.OpenSubKey(@"SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall"))
            {
                if (key != null)
                {
                    using (RegistryKey subKey = key.OpenSubKey(guid))
                    {
                        if (subKey != null)
                        {
                            installLocation = subKey.GetValue("InstallLocation") as string;
                            return true;
                        }
                    }
                }
            }

            return false;
        }

        // Windows API 常量定义
        private const int ASSOCF_INIT_IGNOREUNKNOWN = 0x00000400;
        private const int ASSOCSTR_EXECUTABLE = 2;

        [DllImport("shlwapi.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern int AssocQueryString(
            int flags,
            int str,
            string pszAssoc,
            string pszExtra,
            StringBuilder pszOut,
            ref int pcchOut
        );

        /// <summary>
        /// 获取指定文件扩展名关联的应用程序路径
        /// </summary>
        /// <param name="extension">文件扩展名，如 ".xlsx"</param>
        /// <returns>关联应用程序的完整路径，如果未找到则返回 null</returns>
        public static string GetXlsAssociatedAppPath(string extension)
        {
            // 确保扩展名以点开头
            if (!extension.StartsWith("."))
            {
                extension = "." + extension;
            }

            const int bufferSize = 1024;
            StringBuilder buffer = new StringBuilder(bufferSize);
            int bufferLength = bufferSize;

            int result = AssocQueryString(
                ASSOCF_INIT_IGNOREUNKNOWN,
                ASSOCSTR_EXECUTABLE,
                extension,
                null,
                buffer,
                ref bufferLength
            );

            if (result == 0) // S_OK
            {
                return buffer.ToString().Trim();
            }

            return null; // 没有找到关联程序
        }

        /// <summary>
        /// 检查系统是否有关联程序可打开指定扩展名的文件
        /// </summary>
        public static bool HasAssociatedApp(string extension)
        {
            return GetXlsAssociatedAppPath(extension) != null;
        }
    }

    public static class WindowActivator
    {
        [DllImport("user32.dll")]
        private static extern bool SetForegroundWindow(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);

        [DllImport("user32.dll")]
        private static extern bool IsIconic(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern bool IsZoomed(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern IntPtr GetLastActivePopup(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern bool AttachThreadInput(uint idAttach, uint idAttachTo, bool fAttach);

        [DllImport("kernel32.dll")]
        private static extern uint GetCurrentThreadId();

        [DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

        private const int SW_RESTORE = 9;
        private const int SW_SHOW = 5;
        private const int SW_SHOWMAXIMIZED = 3;
        private const int SW_SHOWMINIMIZED = 2;

        public static void ActivateExistingWindow()
        {
            try
            {
                // 获取当前所有同名进程
                string processName = Process.GetCurrentProcess().ProcessName;
                Process[] processes = Process.GetProcessesByName(processName);

                foreach (Process proc in processes)
                {
                    // 跳过当前进程（因为当前进程尚未显示主窗口）
                    if (proc.Id == Process.GetCurrentProcess().Id)
                        continue;

                    if (proc.MainWindowHandle != IntPtr.Zero)
                    {
                        IntPtr hWnd = proc.MainWindowHandle;
                        ShowWindow(hWnd, SW_RESTORE);
                        SetForegroundWindow(hWnd);
                        return;
                    }
                }
            }
            catch { }
        }

        public static bool ActivateWindow(Process process, bool close = false)
        {
            if (process == null) return false;

            IntPtr hWnd = process.MainWindowHandle;
            if (hWnd == IntPtr.Zero)
            {
                hWnd = FindWindowByProcessId(process.Id);
            }

            if (hWnd != IntPtr.Zero)
            {
                if (IsZoomed(hWnd))
                {
                    ShowWindow(hWnd, SW_SHOWMAXIMIZED);
                }
                if (ForceForegroundWindow(hWnd))
                {
                    if (close)
                    {
                        var popWnd = GetLastActivePopup(hWnd);
                        Log.Debug($"活动窗口是主窗口: {popWnd == hWnd}");
                        if (popWnd == hWnd)
                        {
                            PostMessage(hWnd, WM_CLOSE, IntPtr.Zero, IntPtr.Zero);
                        }
                    }
                    return true;
                }
            }

            return false;
        }

        public static bool MinimizeOrRestoreProcessWindow(Process process)
        {
            if (process == null || process.MainWindowHandle == IntPtr.Zero)
            {
                Log.Debug("指定的进程无效或没有主窗口。");
                return false;
            }

            IntPtr hWnd = process.MainWindowHandle;

            // 检查窗口是否最小化
            if (IsIconic(hWnd))
            {
                // 如果最小化，则恢复窗口
                ShowWindow(hWnd, 9); // SW_RESTORE
                Log.Debug($"恢复了进程 {process.ProcessName} 的主窗口。");
            }
            else
            {
                // 如果未最小化，则最小化窗口
                ShowWindow(hWnd, 6); // SW_MINIMIZE
                Log.Debug($"最小化了进程 {process.ProcessName} 的主窗口。");
            }
            return true;
        }
        public static IntPtr GetFocusedWindowOfProcess(Process process)
        {
            if (process == null) throw new ArgumentNullException(nameof(process));

            IntPtr foregroundHwnd = GetForegroundWindow();
            if (foregroundHwnd == IntPtr.Zero)
                return IntPtr.Zero;

            uint foregroundProcessId;
            GetWindowThreadProcessId(foregroundHwnd, out foregroundProcessId);

            if (foregroundProcessId == process.Id)
                return foregroundHwnd;
            else
                return IntPtr.Zero;
        }

        private static bool ForceForegroundWindow(IntPtr hWnd)
        {
            if (IsIconic(hWnd))
            {
                ShowWindow(hWnd, SW_RESTORE);
            }
            var popWnd = GetLastActivePopup(hWnd);
            if (IntPtr.Zero != popWnd && popWnd != hWnd)
            {
                SetForegroundWindow(popWnd);
                ShowWindow(hWnd, SW_SHOW);
                return true;
            }

            uint foreThreadId = GetWindowThreadProcessId(GetForegroundWindow(), out _);
            uint appThreadId = GetCurrentThreadId();
            uint targetThreadId = GetWindowThreadProcessId(hWnd, out _);

            if (foreThreadId != appThreadId)
            {
                AttachThreadInput(foreThreadId, appThreadId, true);
                AttachThreadInput(targetThreadId, appThreadId, true);
                SetForegroundWindow(hWnd);
                AttachThreadInput(foreThreadId, appThreadId, false);
                AttachThreadInput(targetThreadId, appThreadId, false);
            }
            else
            {
                SetForegroundWindow(hWnd);
            }

            ShowWindow(hWnd, SW_SHOW);
            return true;
        }

        public static bool CloseMainWindow(Process process)
        {
            if (process == null)
                throw new ArgumentNullException(nameof(process));

            IntPtr hWnd = process.MainWindowHandle;
            if (hWnd == IntPtr.Zero)
            {
                return false;
            }

            return PostMessage(hWnd, WM_CLOSE, IntPtr.Zero, IntPtr.Zero);
        }

        [DllImport("user32.dll")]
        private static extern IntPtr GetForegroundWindow();

        private static IntPtr FindWindowByProcessId(int processId)
        {
            IntPtr found = IntPtr.Zero;

            EnumWindows((hWnd, lParam) =>
            {
                GetWindowThreadProcessId(hWnd, out uint windowProcessId);

                if (windowProcessId == processId && IsMainWindow(hWnd))
                {
                    found = hWnd;
                    return false;
                }
                return true;
            }, IntPtr.Zero);

            return found;
        }

        private static bool IsMainWindow(IntPtr hWnd)
        {
            return IsWindowVisible(hWnd) && GetWindowTextLength(hWnd) > 0;
        }

        [DllImport("user32.dll")]
        private static extern bool EnumWindows(EnumWindowsProc enumProc, IntPtr lParam);

        [DllImport("user32.dll")]
        private static extern bool IsWindowVisible(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern int GetWindowTextLength(IntPtr hWnd);

        private delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);

        [DllImport("user32.dll", CharSet = CharSet.Auto)]
        public static extern IntPtr SendMessage(IntPtr hWnd, uint Msg, IntPtr wParam, IntPtr lParam);

        [DllImport("user32.dll", CharSet = CharSet.Auto)]
        public static extern bool PostMessage(IntPtr hWnd, uint Msg, IntPtr wParam, IntPtr lParam);

        public const uint WM_CLOSE = 0x0010;
    }


    

    public class EnumDictionaryJsonConverter<TEnum, TValue> : JsonConverter<IDictionary<TEnum, TValue>>
        where TEnum : struct, Enum
    {
        private readonly JsonConverter<TValue> _valueConverter;
        private readonly Type _valueType;

        public EnumDictionaryJsonConverter()
        {
            var options = new JsonSerializerOptions();            
            _valueType = typeof(TValue);
            _valueConverter = (JsonConverter<TValue>)options.GetConverter(typeof(TValue));
        }

        public override IDictionary<TEnum, TValue> Read(
            ref Utf8JsonReader reader,
            Type typeToConvert,
            JsonSerializerOptions options)
        {
            if (reader.TokenType != JsonTokenType.StartObject)
                throw new JsonException("Expected StartObject token");

            var dictionary = new Dictionary<TEnum, TValue>();

            while (reader.Read())
            {
                if (reader.TokenType == JsonTokenType.EndObject)
                    return dictionary;

                // 读取键（枚举的字符串表示）
                if (reader.TokenType != JsonTokenType.PropertyName)
                    throw new JsonException("Expected PropertyName token");

                string propertyName = reader.GetString();

                // 将字符串转换为枚举
                if (!Enum.TryParse<TEnum>(propertyName, true, out var enumKey))
                {
                    throw new JsonException($"Unable to convert '{propertyName}' to enum type {typeof(TEnum).Name}");
                }

                // 读取值
                reader.Read();
                var value = JsonSerializer.Deserialize<TValue>(ref reader, options);
                dictionary[enumKey] = value;
            }

            return dictionary;
        }

        public override void Write(
            Utf8JsonWriter writer,
            IDictionary<TEnum, TValue> value,
            JsonSerializerOptions options)
        {
            writer.WriteStartObject();

            foreach (var kvp in value)
            {
                // 将枚举转换为字符串作为键
                writer.WritePropertyName(kvp.Key.ToString());
                JsonSerializer.Serialize(writer, kvp.Value, options);
            }

            writer.WriteEndObject();
        }
    }
}
