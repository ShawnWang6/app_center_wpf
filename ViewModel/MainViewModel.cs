using ClosedXML;
using CtrlCenter.AppRptModel;
using CtrlCenter.DataModel;
using CtrlCenter.Excel;
using CtrlCenter.Interfaces;
using CtrlCenter.Logic;
using CtrlCenter.Storage;
using CtrlCenter.Tools;
using DocumentFormat.OpenXml.EMMA;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Wordprocessing;
using Serilog;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Management;
using System.Reflection;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Text.Json;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Input;
using System.Windows.Threading;
using static System.Windows.Forms.VisualStyles.VisualStyleElement.ToolTip;
using MessageBox = System.Windows.MessageBox;

namespace CtrlCenter.ViewModel
{
    public class MainViewModel : INotifyPropertyChanged
    {        
        private readonly ISwitchHisRepos _switchHisRepos;
        private readonly AppModel[] _appModels;
        private readonly RptFileManager _rptFileManager;
        private readonly HashSet<AppViewModel> _runningApp = new HashSet<AppViewModel>();        
        private readonly IDictionary<AppType, FileSystemWatcher> _rptWatchers = new Dictionary<AppType, FileSystemWatcher>();
        private readonly ManagementEventWatcher _appWatcher;        
        private readonly RptHisManager _rptHisManager;
        private readonly AppSetting _appSetting;
        private readonly object _mergedRptGenerationLock = new object();
        private readonly Dictionary<long, Task> _mergedRptGenerationTasks = new Dictionary<long, Task>();
        public readonly bool _hasXlsAssociatedApp = Util.HasAssociatedApp(".xlsx");
        private readonly string ExcelRptTemplate = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "template.xlsx");
        private readonly string _mergedRptCacheFile = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "merged_rpt_cache.json");
        private readonly string Version = FileVersionInfo.GetVersionInfo(Assembly.GetExecutingAssembly().Location).FileVersion;       
        public readonly ObservableCollection<LogEntry> RecentLogs;
        private const double DefaultLeftPanelWidth = 510;
        private const double SplitterWidth = 5;

        private bool _showLog = false;
        public bool ShowLog
        {
            get => _showLog;
            set
            {
                _showLog = value;
                OnPropertyChanged(nameof(ShowLog));
            }
        }

        public bool TopMost
        {
            get => _appSetting.TopMost;
            set
            {
                if (_appSetting.TopMost != value)
                {
                    _appSetting.TopMost = value;
                    Util.SaveAppSetting(_appSetting);
                    OnPropertyChanged();
                    OnPropertyChanged(nameof(TopMostBtnText));
                }
            }
        }
        public string AppTitle
        {
            get => _appSetting.AppTitle?? $"高压开关试验报表管理平台(V{Version})";
            set
            {
                if (_appSetting.AppTitle != value)
                {
                    _appSetting.AppTitle = value;
                    OnPropertyChanged();
                }
            }
        }
        public bool ShowSimTool
        {
            get => _appSetting.Debug??false;
            set
            {
                if (_appSetting.Debug != value)
                {
                    _appSetting.Debug = value;
                    OnPropertyChanged();
                }
            }
        }
        public string TopMostBtnText => TopMost ? "取消置顶": "窗口置顶";
        public bool ShowRptName => false;
        public bool ShowMergeAllButtons => _appSetting.ShowMergeAllButtons;
        public double WindowWidth
        {
            get => _appSetting.WindowWidth > 0 ? _appSetting.WindowWidth : 1054;
            set
            {
                if (value > 0)
                {
                    _appSetting.WindowWidth = value;
                }
            }
        }        

        public double WindowHeight
        {
            get => _appSetting.WindowHeight > 0 ? _appSetting.WindowHeight : 600;
            set
            {
                if (value > 0)
                {
                    _appSetting.WindowHeight = value;
                }
            }
        }

        public double LeftPanelRatio => GetLeftPanelRatio();

        private double GetLeftPanelRatio()
        {
            if (_appSetting.LeftPanelRatio > 0 && _appSetting.LeftPanelRatio < 1)
            {
                return _appSetting.LeftPanelRatio;
            }

            var availableWidth = Math.Max(1, WindowWidth - SplitterWidth);
            var legacyWidth = _appSetting.LeftPanelWidth > 0
                ? _appSetting.LeftPanelWidth
                : DefaultLeftPanelWidth;
            return Math.Clamp(legacyWidth / availableWidth, 0.01, 0.99);
        }

        public void UpdateLeftPanelRatio(double leftWidth, double rightWidth)
        {
            var totalWidth = leftWidth + rightWidth;
            if (leftWidth <= 0 || rightWidth <= 0 || totalWidth <= 0)
            {
                return;
            }

            var ratio = leftWidth / totalWidth;
            if (Math.Abs(_appSetting.LeftPanelRatio - ratio) < 0.0001)
            {
                return;
            }

            _appSetting.LeftPanelRatio = ratio;
            Util.SaveAppSetting(_appSetting);
        }

        public void UpdateWindowSize(double width, double height)
        {
            if (width > 0 && height > 0)
            {
                WindowWidth = width;
                WindowHeight = height;
            }
        }

        public void SaveLayoutSettings()
        {
            Util.SaveAppSetting(_appSetting);
        }

        public ObservableCollection<AppViewModel> Apps { get; set; } = new ObservableCollection<AppViewModel>();
        public ObservableCollection<RptFileViewModel> RptFiles { get; set; } = new ObservableCollection<RptFileViewModel>();
        public ObservableCollection<RptHisViewModel>  RptHis { get; set; } = new ObservableCollection<RptHisViewModel>();

        private IList<RptHisViewModel> _selectedRptHis { get; set; } = new  List<RptHisViewModel>();

        public bool CanOpendMergedRpt { get; set; }
        public bool CanOpendMergedFolder { get; set; } = true;
        public IList<RptHisViewModel> SelectedRptHis
        {
            get => _selectedRptHis;
            set
            {
                if (_selectedRptHis != value)
                {
                    _selectedRptHis = value;
                    CanOpendMergedRpt = _selectedRptHis.Count == 1;
                    OnPropertyChanged(nameof(CanOpendMergedRpt));
                }
            }
        }

        public ICommand ToggleTopmostCommand { get; }
        public ICommand AppSettingCommand { get; }
        public ICommand SimAppRptCommand { get; }
        public ICommand SelectAppRptLocCommand { get; }
        public ICommand DynamicActionCommand { get; }
        public ICommand MergeRptCommand { get; }
        public ICommand PreviewMergedRptCommand { get; }
        public ICommand MergeSwitchRptCommand { get; }
        public ICommand PreviewSwitchRptCommand { get; }
        public ICommand RefreshRptCommand { get; }
        public ICommand OpenMergedRptCommand { get; }
        public ICommand OpenMergedRptFolderCommand { get; }
        public bool CanMergeRpt => RptFiles.Count >= 1;
        public bool CanPreviewMergedRpt => RptFiles.Count >=1;
        private AppModel[] InitApps()
        {
            var apps = new AppModel[]
            {
                new AppModel
                {
                        Type = AppType.ZKC,
                        Guid = "{B15AE66C-F969-4402-BF2E-D719FE6B9DC2}}_is1",
                        //Name = "ZKC1601开关机械特性综合测试系统",
                        Name = " 机械特性测试仪[ZKC]",
                        Exe = "ZKC2601",
                        GetTxtAndSwitchNo = Util.GetTxtAndNoFromZkc,
                        RptPattern = "????????????_*.rpt",
                 },
                 new AppModel
                    {
                        Type = AppType.LRT,
                        Guid = "{28692C18-A1DF-465B-9359-42C6F601243A}_is1",
                        //Name = "三通道回路电阻测试仪后台软件",
                        Name = " 回路电阻测试仪[LRT]",
                        Exe = "IRTest",
                        GetTxtAndSwitchNo = Util.GetTxtAndNoFromLrt,
                        RptPattern = "????????????_ir*.rpt",
                    },
                    new AppModel
                    {
                        Type = AppType.HVC,
                        Guid = string.Empty,
                        //Name = "高压线缆测试系统",
                        Name = " 高压线缆测试仪[HVC]",
                        Exe = "HighVoltCableTestSystem",
                        GetTxtAndSwitchNo = Util.GetTxtAndNoFromHvc,
                        RptPattern = "????????????*.csv",
                        CanSelectRptLoc = false,
                    }
            };


            apps[2].FullName = Util.LoadAppPath(apps[2].Exe);
            if (!string.IsNullOrEmpty(apps[2].FullName))
            {
                apps[2].Location = Path.GetDirectoryName(apps[2].FullName);
            }
            return apps;
        }

        public string _simSelectSwitchNo = "AAA";
        public string SimSelectSwitchNo
        {
            get => _simSelectSwitchNo;
            set
            {
                if (_simSelectSwitchNo != value)
                {
                    _simSelectSwitchNo = value;
                    OnPropertyChanged();
                    // 在这里处理选中省份的逻辑，比如更新关联数据
                }
            }
        }
        public IList<string> SimSwitchNos { get; set; } = new List<string>() { "AAA","BBB", "CCC", "DDD","EEE" };
        public IList<AppType> SimsAppTypes { get; set; } = new List<AppType>() { AppType.ZKC, AppType.LRT, AppType.HVC };
        public AppType _sSimSelectAppType = AppType.ZKC;
        public AppType SimSelectAppType
        {
            get => _sSimSelectAppType;
            set
            {
                if (_sSimSelectAppType != value)
                {
                    _sSimSelectAppType = value;
                    OnPropertyChanged();
                    // 在这里处理选中省份的逻辑，比如更新关联数据
                }
            }
        }

        private void InitAppViewModels(AppModel[] apps)
        {
            foreach (var app in apps)
            {
                Apps.Add(new AppViewModel(app));
            }

            foreach (var model in Apps)
            {
                var app = model.Model;
                string location;
                if (!string.IsNullOrEmpty(app.Guid) && Util.TryGetInstallLocationByGuid(app.Guid, out location))
                {
                    app.Location = location;
                }

                if (!string.IsNullOrEmpty(app.Location))
                {
                    app.FullName = Path.Combine(app.Location, app.Exe + ".exe");
                    app.Process = Util.GetProcess(app.FullName);
                    if (app.Process != null)
                    {
                        Log.Warning($"Monitor {app.Type}({app.Process.Id}) is running");
                        MonitorProcess(model);
                    }
                }

                if (string.IsNullOrEmpty(app.Guid))
                {
                    //app.RptFolder = Util.LoadAppPath(model.RptFolderRegKey);
                    app.RptFolder = Util.ReadAppProfileKey(app.FullName, "Config.ini", "CONFIG", "EXPORT_PATH");
                }
                else if (!string.IsNullOrEmpty(app.Location))
                {
                    app.RptFolder = Path.Combine(app.Location, "sync");
                }

                // Ensure ScanFolder exists
                if (!string.IsNullOrEmpty(app.RptFolder) && !Directory.Exists(app.RptFolder))
                {
                    try
                    {
                        Directory.CreateDirectory(app.RptFolder);
                    }
                    catch (Exception ex)
                    {
                        Log.Warning($"Failed to create rpt folder {app.RptFolder} for {app.FullName}, error:{ex.Message}");
                    }                    
                }
            }
        }
        private readonly IDictionary<string, DateTime> _latestMergedRpts =
            new Dictionary<string, DateTime>(StringComparer.OrdinalIgnoreCase);
        /// <summary>
        //  1. 启动时刷新
        //  2. 手动刷新
        //  3. 扫描到新手动刷新
        //  4. 合并后缓存ScanRptsMaxTimeSpan时间内的文件，若再显示则添加提示(已合并)
        /// </summary>
        void RefreshSwitchRptFiles()
        {
            RptFiles.Clear();
            var isAlternateSwitchGroup = false;
            foreach (var group in _rptFileManager.SwitchFiles
                .OrderBy(group => group.Key, StringComparer.OrdinalIgnoreCase))
            {
                var files = group.Value.Values.OrderBy(file => file.FileType).ToList();
                if (files.All(file => _latestMergedRpts.ContainsKey(GetMergedRptCacheKey(file))))
                {
                    continue;
                }

                for (int i = 0; i < files.Count; i++)
                {
                    var file = files[i];
                    bool merged = _latestMergedRpts.ContainsKey(GetMergedRptCacheKey(file));
                    RptFiles.Add(new RptFileViewModel(file, merged, i == 0, isAlternateSwitchGroup));
                }
                isAlternateSwitchGroup = !isAlternateSwitchGroup;
            }
            OnPropertyChanged(nameof(CanMergeRpt));
            OnPropertyChanged(nameof(CanPreviewMergedRpt));
        }

        private static string GetMergedRptCacheKey(RptFile file)
        {
            return Path.GetFullPath(file.FilePath);
        }

        private void LoadMergedRptCache()
        {
            if (!File.Exists(_mergedRptCacheFile))
            {
                return;
            }

            try
            {
                var cachedFiles = JsonSerializer.Deserialize<Dictionary<string, DateTime>>(
                    File.ReadAllText(_mergedRptCacheFile));
                if (cachedFiles == null)
                {
                    throw new InvalidDataException("合并报表缓存内容为空或格式无效。");
                }

                foreach (var item in cachedFiles)
                {
                    _latestMergedRpts[item.Key] = item.Value;
                }
            }
            catch (Exception ex)
            {
                var message = $"读取已合并报表缓存失败: {ex.Message}";
                Log.Error(ex, message);
                MessageBox.Show(message, "提示");
            }
        }

        public string SaveMergedRptCache()
        {
            var tempFile = _mergedRptCacheFile + ".tmp";
            try
            {
                File.WriteAllText(tempFile, JsonSerializer.Serialize(_latestMergedRpts));
                if (File.Exists(_mergedRptCacheFile))
                {
                    File.Replace(tempFile, _mergedRptCacheFile, null);
                }
                else
                {
                    File.Move(tempFile, _mergedRptCacheFile);
                }

                return string.Empty;
            }
            catch (Exception ex)
            {
                var message = $"保存已合并报表缓存失败: {ex.Message}";
                Log.Error(ex, message);
                return message;
            }
        }
        ManagementEventWatcher MonitorApps(IList<AppViewModel> apps)
        {
            var targetProcesses = apps.Select(o => $"{o.Model.Exe}.exe").ToArray();
            string processFilter = string.Join("' OR ProcessName = '", targetProcesses);
            string queryString = $"SELECT * FROM Win32_ProcessStartTrace WHERE ProcessName = '{processFilter}'";

            WqlEventQuery query = new WqlEventQuery(queryString);
            ManagementEventWatcher watcher = new ManagementEventWatcher(query);
            watcher.EventArrived += (sender, eventArgs) =>
            {
                var process = Util.GetProcess(eventArgs);
                if (process == null) return;

                string processPath = null;
                try
                {
                    processPath = process.MainModule.FileName;
                }
                catch
                {
                    return;
                }

                if (!string.IsNullOrEmpty(processPath))
                {
                    foreach (var app in apps)
                    {
                        if (string.IsNullOrEmpty(app.FullName)) continue;
                        if (!string.Equals(processPath, app.FullName, StringComparison.OrdinalIgnoreCase)) continue;

                        var proc = process;
                        Log.Information($"{app.Model.Type}({process.Id}) started");
                        System.Windows.Application.Current.Dispatcher.BeginInvoke(new Action(() =>
                        {
                            app.Process = proc;
                            MonitorProcess(app);
                        }));
                        process = null;
                        break;
                    }
                }

                if (process != null) process.Dispose();
            };
            watcher.Start();
            return watcher;
        }
        
        private void MonitorScanFolders(IList<AppViewModel> apps)
        {
            foreach (var app in apps)
            {
                if (string.IsNullOrEmpty(app.RptFolder)) continue;

                if (!Directory.Exists(app.RptFolder)) continue;

                if (_rptWatchers.ContainsKey(app.Model.Type)) continue;
                Log.Information($"Monitor: {app.RptFolder}");
                var watcher = new FileSystemWatcher(app.RptFolder)
                {
                    NotifyFilter = NotifyFilters.FileName | NotifyFilters.LastWrite,
                    Filter = app.RptPattern.Remove(0, app.RptPattern.Length - 5),
                    EnableRaisingEvents = true,
                };

                
                watcher.Created += (s, e) => OnFileCreated(app, e);
                watcher.Changed += (s, e) => OnFileChanged(app, e);
                watcher.Error += OnWatcherError;
                // Keep a reference to prevent garbage collection
                _rptWatchers[app.Model.Type] = watcher;
            }
        }
        private void OnFileCreated(AppViewModel model, FileSystemEventArgs e)
        {
            // 延迟一下，等待文件写入完成
            Log.Information($"Detect[{model.Name}]created report: {Path.GetFileName(e.FullPath)}");
        }

        private void OnFileChanged(AppViewModel model, FileSystemEventArgs e)
        {
            //文件修改时，Changed 事件可能会触发多次（因为写入过程中多次写磁盘），
            //建议在事件处理中加入防抖逻辑（比如延迟 500ms 再处理）。
            // 延迟一下，等待文件写入完成
            Log.Information($"Detect[{model.Name}] edited report: {Path.GetFileName(e.FullPath)}");
            Task.Delay(500).ContinueWith(_ =>
            {
                try
                {
                    Log.Information($"File changed: {e.FullPath}");
                    ProcessNewFile(model, e.FullPath);
                }
                catch (Exception ex)
                {
                    Log.Error($"Error in Process changed file[{e.FullPath}]: {ex.Message}");
                }
            });
        }

        private void OnWatcherError(object sender, ErrorEventArgs e)
        {
            Log.Error($"❌ 监控错误: {e.GetException().Message}");
        }
        private void ProcessNewFile(AppViewModel model, string filePath)
        {
            var app = model.Model;
            RptFile rpt = RptFileManager.GetAppNewRptFile(app, filePath, _appSetting);
            if (rpt == null) return;
            System.Windows.Application.Current.Dispatcher.BeginInvoke(new Action(() =>
            {
                _rptFileManager.RefreshAppRptFiles(_appModels, rpt);
                RefreshSwitchRptFiles();
            }));
        }
        
        public string RunningApps { get => string.Join(",", _runningApp.Select(o => o.Model.Type.ToString())); }
        public void CloseRunningApps()
        {
            if (_appWatcher != null)
            {                
                try
                {
                    _appWatcher.Stop();      // 停止监控
                    _appWatcher.Dispose();   // 释放资源
                }
                catch (Exception ex)
                {
                    Log.Error($"Stop app watcher error: {ex.Message}");
                }
            }

            foreach (var app in _runningApp)
            {
                app.Process.EnableRaisingEvents = false;
                Log.Information($"Activate and close {app.Model.Type}");
                WindowActivator.ActivateWindow(app.Process, true);
            }
        }
        private bool MonitorProcess(AppViewModel app)
        {
            if (app == null || app.Process == null) return false;
            if (_runningApp.Contains(app)) 
            {
                Log.Error($"多次监控到{app.Model.Type}启动, id:{app.Process.Id}");
                return false;
            }

            _runningApp.Add(app);
            app.Process.EnableRaisingEvents = true;
            app.Process.Exited += OnProcessExited;

            if (app.Process.HasExited)
            {
                Log.Warning($"监控到{app?.Model.Type}退出, id:{app.Process.Id}");
                OnProcessExited(app.Process, EventArgs.Empty);
            }
            return true;
        }
        private void OnProcessExited(object sender, EventArgs e)
        {
            var process = sender as Process;
            if (process == null) return;
            Log.Information($"Monitor process {process.Id} exited");
            System.Windows.Application.Current.Dispatcher.BeginInvoke(new Action(() =>
            {
                var app = _runningApp.FirstOrDefault(o => o.Process != null && o.Process.Id == process.Id);
                if (app == null || app.Process == null) 
                {
                    Log.Warning($"退出进程[{process.Id}]未在监控之中");
                    return;
                }

                var pid = process.Id;                
                app.Process.Exited -= OnProcessExited;
                app.Process.Dispose();
                app.Process = null;
                _runningApp.Remove(app);
                Log.Warning($"Remove {app?.Model.Type}({pid}) from running list");
            }));
        }

        public MainViewModel(ISwitchHisRepos switchHisRepos, AppSetting appSetting)
        {
            _switchHisRepos = switchHisRepos;
            _appSetting = appSetting;
            if (_appSetting.LeftPanelRatio <= 0 || _appSetting.LeftPanelRatio >= 1)
            {
                _appSetting.LeftPanelRatio = GetLeftPanelRatio();
            }
            _rptFileManager = new RptFileManager(appSetting);
            _rptHisManager = new RptHisManager(_switchHisRepos, appSetting);
            _appModels = InitApps();
            InitAppViewModels(_appModels);
            _appWatcher = MonitorApps(Apps);
            LoadMergedRptCache();
            _rptFileManager.RefreshAppRptFiles(_appModels.ToList());
            RefreshSwitchRptFiles();
            MonitorScanFolders(Apps);
            _rptHisManager.LoadRptHis(); //TODO init it on app start OnStartup
            RecentLogs = new ObservableCollection<LogEntry>();

            //bing mode to view model
            RptHis.Clear();
            foreach (var entity in _rptHisManager.RptHis)
            {
                RptHis.Add(new RptHisViewModel(entity));
            }
            ToggleTopmostCommand = new RelayCommand<MainViewModel> (ExecuteToggleTopmost);
            AppSettingCommand = new RelayCommand<MainViewModel>(ExecuteAppSetting);
            SimAppRptCommand = new RelayCommand<MainViewModel>(ExecuteSimAppRpt);            
            SelectAppRptLocCommand = new RelayCommand<AppViewModel>(ExecuteSelectAppRptLoc);
            DynamicActionCommand = new RelayCommand<AppViewModel>(ExecuteDynamicAction);

            MergeRptCommand = new RelayCommand<ObservableCollection<RptFileViewModel>>(ExecuteMergeRpt);
            PreviewMergedRptCommand = new RelayCommand<ObservableCollection<RptFileViewModel>>(ExecutePreviewMergedRpt);
            MergeSwitchRptCommand = new RelayCommand<string>(ExecuteMergeSwitchRpt);
            PreviewSwitchRptCommand = new RelayCommand<string>(ExecutePreviewSwitchRpt);
            RefreshRptCommand = new RelayCommand<ObservableCollection<RptFileViewModel>>(ExecuteRefreshRptCommand);

            OpenMergedRptCommand = new RelayCommand<ObservableCollection<RptHisViewModel>>(ExecuteOpenMergedRpt);
            OpenMergedRptFolderCommand = new RelayCommand<ObservableCollection<RptHisViewModel>>(ExecuteOpenMergedRptFolder);
        }
        private void ExecuteToggleTopmost(MainViewModel myself)
        {
            TopMost = !TopMost;
        }
        private void ExecuteAppSetting(MainViewModel myself)
        {
            
        }
        private void ExecuteSimAppRpt(MainViewModel myself)
        {
            var app = _appModels[(int)SimSelectAppType];
            Log.Debug($"模拟报表 {SimSelectSwitchNo}/{SimSelectAppType}/{app.RptFolder}");
            var rptFolder = app.RptFolder;
            if (string.IsNullOrEmpty(rptFolder)) return;
            if (SimSelectAppType == AppType.LRT)
            {
                Util.SimLrtReport(rptFolder, SimSelectSwitchNo);

            }
            if (SimSelectAppType == AppType.ZKC)
            {
                Util.SimZkcReport(rptFolder, SimSelectSwitchNo);
            }
            if (SimSelectAppType == AppType.HVC)
            {
                Util.SimHvcReport(rptFolder, SimSelectSwitchNo);
            }
        }
        private void ExecuteMergeRpt(ObservableCollection<RptFileViewModel> rptFiles)
        {
            var switchNos = RptFiles
                .Select(rpt => rpt.SwitchNo)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();
            if (switchNos.Count == 0)
            {
                return;
            }

            var alreadyMerged = switchNos
                .SelectMany(switchNo => _rptFileManager.SwitchFiles[switchNo].Values
                    .Where(file => _latestMergedRpts.ContainsKey(GetMergedRptCacheKey(file)))
                    .Select(file => $"{switchNo}:{file.FileType}"))
                .ToList();
            if (alreadyMerged.Count > 0)
            {
                string result = string.Join(", ", alreadyMerged);
                if (MessageBox.Show($"以下报表已经合并过: {result}, 继续合并?", "提示", MessageBoxButton.YesNo) != MessageBoxResult.Yes)
                {
                    return;
                }
            }

            var errors = new List<string>();
            int mergedCount = 0;
            foreach (var switchNo in switchNos)
            {
                var (ok, error) = MergeSwitchFiles(switchNo);
                if (ok)
                {
                    mergedCount++;
                    var cacheError = SaveMergedRptCache();
                    if (!string.IsNullOrEmpty(cacheError))
                    {
                        errors.Add($"{switchNo} 缓存: {cacheError}");
                    }
                }
                else
                {
                    errors.Add($"{switchNo}: {error}");
                }
            }

            RefreshSwitchRptFiles();
            var summary = $"合并完成: 成功 {mergedCount}/{switchNos.Count}";
            if (errors.Count > 0)
            {
                summary += $"\r\n失败: {string.Join("\r\n", errors)}";
            }
            MessageBox.Show(summary, "提示");
        }

        private void ExecuteMergeSwitchRpt(string switchNo)
        {
            if (string.IsNullOrEmpty(switchNo)
                || !_rptFileManager.SwitchFiles.TryGetValue(switchNo, out var switchFiles))
            {
                return;
            }

            var mergedTypes = switchFiles.Values
                .Where(file => _latestMergedRpts.ContainsKey(GetMergedRptCacheKey(file)))
                .Select(file => file.FileType)
                .ToList();
            if (mergedTypes.Count > 0
                && MessageBox.Show(
                    $"{switchNo} 的以下类型报表已经合并过: {string.Join(",", mergedTypes)}, 继续合并?",
                    "提示",
                    MessageBoxButton.YesNo) != MessageBoxResult.Yes)
            {
                return;
            }

            var (ok, error) = MergeSwitchFiles(switchNo);
            RefreshSwitchRptFiles();
            var cacheError = ok ? SaveMergedRptCache() : string.Empty;
            var result = ok ? "成功" : $"失败: {error}";
            if (!string.IsNullOrEmpty(cacheError))
            {
                result += $"\r\n{cacheError}";
            }
            MessageBox.Show($"合并报表 {switchNo}: {result}", "提示");
        }

        private (bool Ok, string Error) MergeSwitchFiles(string switchNo)
        {
            if (!_rptFileManager.SwitchFiles.TryGetValue(switchNo, out var switchFiles))
            {
                return (false, "未找到该开关编号的报表文件。");
            }

            var (ok, error, entity) = _rptHisManager.SaveRptfiles(switchFiles);
            if (!ok)
            {
                return (false, error);
            }

            GenerateMergedRptInBackground(entity);
            RptHis.Add(new RptHisViewModel(entity));
            foreach (var rpt in switchFiles.Values)
            {
                _latestMergedRpts[GetMergedRptCacheKey(rpt)] = DateTime.Now;
            }
            return (true, string.Empty);
        }

        private void GenerateMergedRptInBackground(SwitchHisEntity entity)
        {
            Task generationTask;
            lock (_mergedRptGenerationLock)
            {
                if (_mergedRptGenerationTasks.TryGetValue(entity.Id, out var existingTask)
                    && !existingTask.IsCompleted)
                {
                    return;
                }

                generationTask = Task.Run(() => GenerateMergedRpt(entity));
                _mergedRptGenerationTasks[entity.Id] = generationTask;
            }

            _ = generationTask.ContinueWith(completedTask =>
            {
                lock (_mergedRptGenerationLock)
                {
                    if (_mergedRptGenerationTasks.TryGetValue(entity.Id, out var registeredTask)
                        && ReferenceEquals(registeredTask, completedTask))
                    {
                        _mergedRptGenerationTasks.Remove(entity.Id);
                    }
                }
            }, TaskScheduler.Default);
        }

        private void GenerateMergedRpt(SwitchHisEntity entity)
        {
            try
            {
                var rptHis = new RptHisViewModel(entity);
                var rpts = Util.ParseRptHisJson(entity.RptJson);
                var printFile = GenPrintXlsFile(rptHis);
                var errMsg = ExcelRptGenerator.GenerateReport(
                    _appSetting, ExcelRptTemplate, printFile, rpts, showWaitCursor: false);
                if (!string.IsNullOrEmpty(errMsg))
                {
                    Log.Error($"后台生成历史报表[{entity.Id}]失败: {errMsg}");
                    return;
                }

                var saveError = _switchHisRepos.SetExcel(entity.Id, File.ReadAllBytes(printFile));
                if (!string.IsNullOrEmpty(saveError))
                {
                    Log.Error($"缓存历史报表[{entity.Id}]失败: {saveError}");
                    return;
                }

                Log.Information($"后台生成历史报表[{entity.Id}]成功: {printFile}");
            }
            catch (Exception ex)
            {
                Log.Error(ex, $"后台生成历史报表[{entity.Id}]异常");
            }
        }

        private bool IsMergedRptGenerating(long hisId)
        {
            lock (_mergedRptGenerationLock)
            {
                return _mergedRptGenerationTasks.TryGetValue(hisId, out var task)
                    && !task.IsCompleted;
            }
        }

        public bool HasRunningMergedRptGeneration
        {
            get
            {
                lock (_mergedRptGenerationLock)
                {
                    return _mergedRptGenerationTasks.Values.Any(task => !task.IsCompleted);
                }
            }
        }

        string TryOpenRptXls(string fileName)
        {
            try
            {
                // 尝试使用系统默认关联程序打开一个测试文件
                // 注意：实际使用时应使用一个真实存在的临时文件路径
                var startInfo = new ProcessStartInfo
                {
                    FileName = fileName,
                    UseShellExecute = true   // 必须设置为 true
                };
                Process.Start(startInfo);
                // 如果上面这行没有抛出异常，通常意味着存在关联程序
                // 但需要注意，即使有关联，也可能因其他原因启动失败
                return string.Empty;
            }
            catch (Exception ex)
            {
                // 如果抛出异常，则可能没有关联程序，或关联程序不可用
                // 这里可以处理“没有找到关联应用”的逻辑
                return $"打开文件败: {ex.Message}";
            }
        }
        private void ExecutePreviewMergedRpt(ObservableCollection<RptFileViewModel> rptFiles)
        {
            var switchNos = rptFiles
                .Select(rpt => rpt.SwitchNo)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();
            var errors = new List<string>();
            var previewFiles = new List<string>();
            foreach (var switchNo in switchNos)
            {
                if (!_rptFileManager.SwitchFiles.TryGetValue(switchNo, out var switchFiles))
                {
                    continue;
                }

                var (previewFile, error) = GeneratePreview(switchFiles);
                if (!string.IsNullOrEmpty(error))
                {
                    errors.Add($"{switchNo}: {error}");
                }
                else
                {
                    previewFiles.Add(previewFile);
                }
            }

            if (!_hasXlsAssociatedApp && previewFiles.Count > 0)
            {
                MessageBox.Show($"预览文件已生成:\r\n{string.Join("\r\n", previewFiles)}", "提示");
            }
            if (errors.Count > 0)
            {
                MessageBox.Show($"预览失败:\r\n{string.Join("\r\n", errors)}", "提示");
            }
        }

        private void ExecutePreviewSwitchRpt(string switchNo)
        {
            if (string.IsNullOrEmpty(switchNo)
                || !_rptFileManager.SwitchFiles.TryGetValue(switchNo, out var switchFiles))
            {
                return;
            }

            var (previewFile, error) = GeneratePreview(switchFiles);
            if (!string.IsNullOrEmpty(error))
            {
                MessageBox.Show($"预览报表 {switchNo} 失败: {error}", "提示");
            }
            else if (!_hasXlsAssociatedApp)
            {
                MessageBox.Show($"预览文件已生成:\r\n{previewFile}", "提示");
            }
        }

        private (string PreviewFile, string Error) GeneratePreview(IDictionary<AppType, RptFile> switchFiles)
        {
            var previewFile = GenPreviewXlsFile();
            var error = ExcelRptGenerator.GenerateReport(
                _appSetting, ExcelRptTemplate, previewFile, switchFiles);
            if (string.IsNullOrEmpty(error) && _hasXlsAssociatedApp)
            {
                error = TryOpenRptXls(previewFile);
            }
            return (previewFile, error);
        }

        string _previewFolder;
        readonly string _tmpFold = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "his");
        string GenPrintXlsFile(RptHisViewModel rptHis)
        {
            if (!Directory.Exists(_tmpFold)) Directory.CreateDirectory(_tmpFold);

            var excelNameFormat = _appSetting?.ExcelNameFormat;
            var nameFormat = string.IsNullOrWhiteSpace(excelNameFormat?.FileNameFormat)
                ? ExcelNameFormat.DefaultFileNameFormat
                : excelNameFormat.FileNameFormat;
            var timeFormat = string.IsNullOrWhiteSpace(excelNameFormat?.TimeFormat)
                ? ExcelNameFormat.DefaultTimeFormat
                : excelNameFormat.TimeFormat;

            var fileName = Util.ExcelNameBuilder.Build(
                nameFormat, rptHis.SwitchNo, rptHis.MinTime, rptHis.Id, timeFormat);
            return Path.Combine(_tmpFold, $"{fileName}.xlsx");
        }
        string GenPreviewXlsFile()
        {
            if (string.IsNullOrEmpty(_previewFolder) || !Directory.Exists(_previewFolder))
            {
                _previewFolder = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "preview");
                if (!Directory.Exists(_previewFolder)) Directory.CreateDirectory(_previewFolder);
            }
            return Path.Combine(_previewFolder, $"{Guid.NewGuid().ToString()}.xlsx");
        }
        private void ExecuteOpenMergedRpt(ObservableCollection<RptHisViewModel> rptHis)
        {            
            if (SelectedRptHis.Count != 1) return;

            var selectedRpt = SelectedRptHis[0];
            if (IsMergedRptGenerating(selectedRpt.Model.Id))
            {
                System.Windows.MessageBox.Show("报表正在后台生成，请稍候再尝试打开。");
                return;
            }

            if (!TryPrepareMergedRptFile(selectedRpt, out var printFile, out var error))
            {
                System.Windows.MessageBox.Show(error);
                return;
            }

            if (!_hasXlsAssociatedApp)
            {
                System.Windows.MessageBox.Show($"报表文件已生成，未发现关联程序打开它(是否安装了Office或者WPS): \r\n报表文件:{printFile}");
                return;
            }

            var errMsg = TryOpenRptXls(printFile);
            if (!string.IsNullOrEmpty(errMsg))
            {
                var processIds = FileLockHelper.GetLockingProcessIds(printFile);
                if (processIds.Count == 0)
                {
                    var msg = $"该文件未被任何进程占用，但是{errMsg}";
                    Log.Error(msg);
                    System.Windows.MessageBox.Show(msg);
                    return;
                }
                try
                {
                    using (var proc = Process.GetProcessById((int)processIds[0]))
                    {
                        Log.Warning($"报表文件({printFile})被进程({proc.Id})占用，尝试激活它");
                        WindowActivator.ActivateWindow(proc);
                    }
                }
                catch(Exception ex)
                {
                    var msg = $"报表文件({printFile})未其他进程占用，未能操作该进程: {ex.Message}";
                    Log.Warning(msg);
                    System.Windows.MessageBox.Show(msg);
                }
                return;
            }
        }

        private bool TryPrepareMergedRptFile(RptHisViewModel rptHis, out string printFile, out string error)
        {
            printFile = string.Empty;
            error = string.Empty;

            try
            {
                printFile = GenPrintXlsFile(rptHis);
                if (File.Exists(printFile)) return true;

                var excelBytes = _switchHisRepos.GetExcel(rptHis.Model.Id);
                if (excelBytes != null && excelBytes.Length > 0)
                {
                    File.WriteAllBytes(printFile, excelBytes);
                    return true;
                }

                var rpts = Util.ParseRptHisJson(rptHis.Model.RptJson);
                error = ExcelRptGenerator.GenerateReport(_appSetting, ExcelRptTemplate, printFile, rpts);
                if (!string.IsNullOrEmpty(error))
                {
                    error = $"生成打表失败: {error}";
                    return false;
                }

                var saveError = _switchHisRepos.SetExcel(rptHis.Model.Id, File.ReadAllBytes(printFile));
                if (!string.IsNullOrEmpty(saveError))
                {
                    Log.Error($"更新历史xls报表[{rptHis.Model.Id}]失败: {saveError}");
                }

                return true;
            }
            catch (Exception ex)
            {
                error = $"生成报表文件失败!\r\n文件:{printFile}\r\n原因:{ex.Message}";
                Log.Error(ex, error);
                return false;
            }
        }

        private void ExecuteOpenMergedRptFolder(ObservableCollection<RptHisViewModel> rptHis)
        {
            if (SelectedRptHis.Count == 1)
            {
                var selectedRpt = SelectedRptHis[0];
                if (IsMergedRptGenerating(selectedRpt.Model.Id))
                {
                    System.Windows.MessageBox.Show("报表正在后台生成，请稍候再尝试打开。");
                    return;
                }

                if (!TryPrepareMergedRptFile(selectedRpt, out var printFile, out var error))
                {
                    System.Windows.MessageBox.Show(error);
                    return;
                }

                try
                {
                    Process.Start(new ProcessStartInfo
                    {
                        FileName = "explorer.exe",
                        Arguments = $"/select,\"{printFile}\"",
                        UseShellExecute = true
                    });
                }
                catch (Exception ex)
                {
                    var message = $"打开报表文件目录失败: {ex.Message}";
                    Log.Error(ex, message);
                    System.Windows.MessageBox.Show(message);
                }
                return;
            }

            try
            {
                if (!Directory.Exists(_tmpFold)) Directory.CreateDirectory(_tmpFold);
                Process.Start(new ProcessStartInfo
                {
                    FileName = "explorer.exe",
                    Arguments = $"\"{_tmpFold}\"",
                    UseShellExecute = true
                });
            }
            catch (Exception ex)
            {
                var message = $"打开报表文件目录失败: {ex.Message}";
                Log.Error(ex, message);
                System.Windows.MessageBox.Show(message);
            }
        }

        private void ExecuteRefreshRptCommand(ObservableCollection<RptFileViewModel> rptFiles)
        {
            RefreshSwitchRptFiles();
        }

        public event PropertyChangedEventHandler PropertyChanged;

        protected virtual void OnPropertyChanged([CallerMemberName] string propertyName = null)
        {
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(propertyName));
        }

        private void ExecuteSelectAppRptLoc(AppViewModel model)
        {
            // 设置报表输出位置
            //System.Windows.MessageBox.Show($"设置{model.Name}报表文件夹");
            var app = model.Model;
            string folder;
            using var dlg = new FolderBrowserDialog();
            dlg.UseDescriptionForTitle = true;
            dlg.Description = $"选择{model.Name}报表文件夹";
            dlg.RootFolder = Environment.SpecialFolder.MyComputer;
            dlg.ShowNewFolderButton = false;
            if (dlg.ShowDialog() != DialogResult.OK) return;

            folder = dlg.SelectedPath;
            if (string.IsNullOrEmpty(folder)) return;
            // 不区分大小写比较，返回 bool
            if (string.Equals(app.RptFolder, folder, StringComparison.OrdinalIgnoreCase))
            {
                System.Windows.MessageBox.Show($"文件夹未改变");
                return;
            }
            
            //保存至内存
            app.RptFolder = folder;
            //保存至注册表
            Util.SaveAppPath(model.RptFolderRegKey, folder);

            //切换监控目录
            if (_rptWatchers.TryGetValue(app.Type, out var watcher))
            {
                try
                {
                    if (watcher.EnableRaisingEvents)
                    {
                        watcher.EnableRaisingEvents = false;
                    }

                    // 2. 更新监控路径
                    Log.Information($"Update rpt folder from {watcher.Path} to {folder}");
                    watcher.Path = folder;

                    // 3. 重新设置其他属性（如果需要）
                    //watcher.IncludeSubdirectories = true;
                    //watcher.Filter = "*.*";

                    // 4. 启动新监控
                    watcher.EnableRaisingEvents = true;
                }
                catch(Exception ex)
                {
                    Log.Error($"Remonitor rpt path failed: {ex}");
                }
            }
            else
            {
                //启动新的monitor,已存在的不会重新创建
                MonitorScanFolders(Apps);
            }
        }


        private void ExecuteDynamicAction(AppViewModel model)
        {
            var app = model.Model;
            if (app == null) return;
            //System.Windows.MessageBox.Show($"{app.ActionText} : {app.Name}");
            if (app.Process != null)
            {
                var close = model.ActionText.Contains("关闭");
                WindowActivator.ActivateWindow(app.Process, close);
                if (!close && TopMost) //最顶端时就最小化
                {
                    WindowActivator.MinimizeOrRestoreProcessWindow(Process.GetCurrentProcess());
                }
            }
            else if (!string.IsNullOrEmpty(app.FullName))
            {
                Util.StartApp(app.FullName);
            }
            else if (app.Type == AppType.HVC)
            {
                OnBrowseApp(model);
            }
        }

        void OnBrowseApp(AppViewModel model)
        {
            var app = model.Model;
            string folder = null;
            using (var dlg = new FolderBrowserDialog())
            {
                dlg.Description = "选择程序的安装目录";
                dlg.UseDescriptionForTitle = true;
                dlg.RootFolder = Environment.SpecialFolder.MyComputer;
                dlg.ShowNewFolderButton = false;
                if (dlg.ShowDialog() == DialogResult.OK)
                {
                    folder = dlg.SelectedPath;
                }
            }

            if (string.IsNullOrEmpty(folder)) return;

            var files = new List<string>();
            foreach (string file in Util.FindFilesEnumerable(folder, $"{app.Exe}.exe"))
            {
                files.Add(file);
                break;
            }

            if (files.Count == 0)
            {
                System.Windows.MessageBox.Show($"未能找到目标文件 {app.Exe}.exe", "提示");
                return;
            }

            app.FullName = files.First();
            Util.SaveAppPath(app.Exe, app.FullName);
            app.Location = Path.GetDirectoryName(app.FullName);
            app.Process = Util.GetProcess(app.FullName);            
            MonitorProcess(model);
        }
    }

    public class RelayCommand<T> : ICommand
    {
        private readonly Action<T> _execute;
        private readonly Func<T, bool> _canExecute;

        public RelayCommand(Action<T> execute, Func<T, bool> canExecute = null)
        {
            _execute = execute;
            _canExecute = canExecute;
        }

        public bool CanExecute(object parameter) => _canExecute?.Invoke((T)parameter) ?? true;
        public void Execute(object parameter) => _execute((T)parameter);

        public event EventHandler CanExecuteChanged
        {
            add => CommandManager.RequerySuggested += value;
            remove => CommandManager.RequerySuggested -= value;
        }
        
    }
    public class LogEntry
    {
        public DateTime Time { get; set; }
        public string Message { get; set; }
    }
}
