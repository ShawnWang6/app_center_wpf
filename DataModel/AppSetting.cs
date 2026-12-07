using CtrlCenter.Storage;
using System;
using System.Collections.Generic;
using System.ComponentModel.DataAnnotations;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace CtrlCenter.DataModel
{
    public class ExcelNameFormat
    {
        public const string DefaultFileNameFormat = "{SwitchNo}_{Time}_{Id}";
        public const string DefaultTimeFormat = "yyyyMMdd_HHmmss";
        public string FileNameFormat { get; set; } = DefaultFileNameFormat;
        public string TimeFormat { get; set; } = DefaultTimeFormat;
    }
    public class AppSetting
    {
        public string AppTitle { get; set; }

        /// <summary>
        //  RptHisManager从数据库加载历史最大间隔
        /// </summary>
        public TimeSpan LoadHisMaxTimeSpan { get; set; } = TimeSpan.FromDays(7);

        public DbOptions DbOptions { get; set; } = new DbOptions();
        
        //[Range(1, 100, ErrorMessage = "重试次数必须在1-100之间")]
        //public int MaxRetryCount { get; set; }

        public bool EnableLogging { get; set; }

        public bool TopMost { get; set; } = false;

        public bool ShowMergeAllButtons { get; set; } = false;

        public int LeftPanelWidth { get; set; } = 0;

        public double LeftPanelRatio { get; set; } = 0;

        public double WindowWidth { get; set; } = 1054;

        public double WindowHeight { get; set; } = 600;

        public bool? Debug { get; set; }

        //[Required]
        //public EmailSettings Email { get; set; }

        /// <summary>
        //  仅描扫描改时间戳据当前时间最大的时间间隔(单位秒), 默认只扫描最近5分钟的报表文件
        /// </summary>
        public long ScanFileMaxTimeSpanSec { get; set; } = 300;

        public int? ScanPct100RowCount { get; set; } = 1;

        //扫码枪输入配置
        //类型：DLQ，厂商：XXX公司，型号：DLQ-23-HW，ID：DLQ0E0A01001202609210066，生产日期：2526年09月21日
        public string BarcodeIdRegex { get; set; } //匹配开关编号正则
        public int? BarcodeIdSize { get; set; } //取ID后几位

        public uint CfgVer{ get; set; } //26092513,用于调整默认参数

        public ExcelNameFormat ExcelNameFormat{ get; set; } = new ExcelNameFormat();
    }
}
