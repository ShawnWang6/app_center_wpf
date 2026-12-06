using CtrlCenter.DataModel;
using CtrlCenter.Tools;
using Serilog;
using System.IO;
using System.Text.RegularExpressions;

namespace CtrlCenter.Logic
{
    class RptFileManager
    {
        private readonly AppSetting _appSetting;

        public RptFileManager(AppSetting appSetting)
        {
            _appSetting = appSetting;
        }

        /// <summary>
        //  最近做了试验的报表文件信息
        /// </summary>
        public RptFile Master { get; set; }
        /// <summary>
        //  每个开关编号下，各类型最新的报表文件
        /// </summary>
        public Dictionary<string, Dictionary<AppType, RptFile>> SwitchFiles { get; set; }
            = new Dictionary<string, Dictionary<AppType, RptFile>>(StringComparer.OrdinalIgnoreCase);

        /// <summary>
        //  扫描到的ScanFileTimeStampMin之内的文件，key为小写文件名(不含路径)
        /// </summary>
        public Dictionary<string, RptFile> LatestFiles { get; set; } = new Dictionary<string, RptFile>();

        void RescanRptFiles(IList<AppModel> apps)
        {
            // Get the current timestamp

            long earliestTimestamp = Util.GetAllowRptTimestamp(_appSetting.ScanFileMaxTimeSpanSec);

            // Temporary dictionary to store the latest files during this scan
            var newLatestFiles = new Dictionary<string, RptFile>(StringComparer.OrdinalIgnoreCase);

            // Scan each app's ScanFolder
            foreach (var app in apps)
            {
                if (string.IsNullOrEmpty(app.RptFolder) || !Directory.Exists(app.RptFolder))
                {
                    Log.Warning($"ScanFolder does not exist for app: {app.Name}");
                    continue;
                }

                // Get all files in the ScanFolder
                var files = Directory.GetFiles(app.RptFolder, app.RptPattern);
                foreach (var file in files)
                {
                    var fileName = Path.GetFileName(file);
                    fileName = fileName.ToLower();
                    var fileTimestamp = GetTimestampFromFileName(fileName);
                    if (fileTimestamp == null) continue;
                    if (fileTimestamp.Value < earliestTimestamp )
                    {
                        continue;
                    }

                    // Check if the file already exists in the original LatestFiles
                    if (LatestFiles.TryGetValue(fileName, out var existingRptFile))
                    {
                        newLatestFiles[fileName] = existingRptFile;
                    }
                    else
                    {
                        // Create a new RptFile object
                        var (content, switchNo) = app.GetTxtAndSwitchNo(file, _appSetting);
                        var newRptFile = new RptFile
                        {
                            TimeStamp = fileTimestamp.Value,
                            FileType = app.Type,
                            SwitchNo = switchNo,
                            FilePath = file,
                            Content = content,
                            FileNameLowerCase = fileName

                        };
                        newLatestFiles[fileName] = newRptFile;
                    }
                }
            }

            // Update LatestFiles with the new scan results
            LatestFiles = newLatestFiles;
        }

        public void RefreshAppRptFiles(IList<AppModel> apps, RptFile rpt = null)
        {
            if (rpt == null)
            {
                RescanRptFiles(apps);
            }
            else
            {
                long earliestTimestamp = Util.GetAllowRptTimestamp(_appSetting.ScanFileMaxTimeSpanSec);
                if (rpt.TimeStamp < earliestTimestamp)
                {
                    return;
                }
                if (LatestFiles.ContainsKey(rpt.FileNameLowerCase))
                {
                    return;
                }
                LatestFiles.Add(rpt.FileNameLowerCase, rpt);
            }

            var newMaster = LatestFiles.Values.OrderByDescending(r => r.TimeStamp).FirstOrDefault();
            if (newMaster == null || Master == null)
            {
                if (newMaster != null || Master != null)
                {
                    Master = newMaster;
                }
            }
            else if (Master.TimeStamp != newMaster.TimeStamp || Master.FilePath != newMaster.FilePath)
            {
                Master = newMaster;
                Log.Information($"Master updated: {Master.FilePath}");
            }

            SwitchFiles = LatestFiles.Values
                .Where(rpt => !string.IsNullOrWhiteSpace(rpt.SwitchNo))
                .GroupBy(rpt => rpt.SwitchNo, StringComparer.OrdinalIgnoreCase)
                .OrderBy(group => group.Key, StringComparer.OrdinalIgnoreCase)
                .ToDictionary(
                    group => group.Key,
                    group => group
                        .GroupBy(rpt => rpt.FileType)
                        .Select(typeGroup => typeGroup.OrderByDescending(rpt => rpt.TimeStamp).First())
                        .ToDictionary(rpt => rpt.FileType, rpt => rpt),
                    StringComparer.OrdinalIgnoreCase);
        }

        /// <summary>
        /// Extracts the timestamp from the file name.
        /// Assumes the timestamp is the first part of the file name, separated by '_'.
        /// </summary>
        /// <param name="fileName">The file name to extract the timestamp from.</param>
        /// <returns>The timestamp as a long, or null if invalid.</returns>

        private static readonly Regex _timestampRegex = new Regex(@"^(?<timestamp>\d{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])\d{6}).*\.(?:rpt|csv)$", RegexOptions.Compiled);
        private static long? GetTimestampFromFileName(string fileName)
        {
            Match match = _timestampRegex.Match(fileName);
            if (match.Success)
            {
                return long.Parse(match.Groups["timestamp"].Value);
            }
            return null;
        }

        public static RptFile GetAppNewRptFile(AppModel app, string filePath, AppSetting setting)
        {
            if (app == null) return null;
            var fileName = Path.GetFileName(filePath);
            Match match = _timestampRegex.Match(fileName);
            if (!match.Success)
            {
                Log.Warning($"线程[{Thread.CurrentThread.ManagedThreadId}] 未能识{app.Name}报表文件: {filePath}");
                return null;
            }
            var (content, switchNo) = app.GetTxtAndSwitchNo(filePath, setting);
            if (string.IsNullOrEmpty(switchNo))
            {
                Log.Warning($"线程[{Thread.CurrentThread.ManagedThreadId}] 未能识{app.Name} 文件{filePath}的开关编号");
                return null;
            }
            var fileTimestamp = GetTimestampFromFileName(fileName);
            return new RptFile
            {
                TimeStamp = fileTimestamp.Value,
                FileType = app.Type,
                SwitchNo = switchNo,
                FilePath = filePath,
                Content = content,
                FileNameLowerCase = fileName.ToLower()
            };
        }

    }

}
