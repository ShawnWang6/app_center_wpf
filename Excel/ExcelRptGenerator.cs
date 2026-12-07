using ClosedXML.Excel;
using CtrlCenter.AppRptModel;
using CtrlCenter.DataModel;
using CtrlCenter.Tools;
using DocumentFormat.OpenXml.Office2016.Excel;
using DocumentFormat.OpenXml.Spreadsheet;
using Serilog;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Controls;
using System.Windows.Input;

namespace CtrlCenter.Excel
{
    public static class ExcelRptGenerator
    {
        static class RptPlaceholder
        {
            public const string DepName = "dep_name";
            public const string SwitchNo = "switch_no";
            public const string LineName = "line_name";
            public const string SwitchModel = "switch_model";
            //"2026-01-16  12:53:05" {{lrt_ra}}	{{lrt_ra_r}}	
            //{{lrt_rb}}	{{lrt_rb_r}}	{{lrt_rc}}	{{lrt_rc_r}}
            //{{lrt_rth}}	{{lrt_c}}	{{lrt_c_r}}	{{lrt_cth}}
            public const string LrtOperDate = "lrt_oper_date";
            public const string LrtRa = "lrt_ra";
            public const string LrtRaOk = "lrt_ra_r";
            public const string LrtRb = "lrt_rb";
            public const string LrtRbOk = "lrt_rb_r";
            public const string LrtRc = "lrt_rc";
            public const string LrtRcOk = "lrt_rc_r";
            public const string LrtRth = "lrt_rth";
            public const string LrtC = "lrt_c";
            public const string LrtCOk = "lrt_c_r";
            public const string LrtCth = "lrt_cth";
            //{{wvt_time}}		{{wvt_dc}}		{{wvt_ac}}		{{wvt_result}}	
            public const string WvtOperDate = "wvt_oper_date";
            public const string WvtDc = "wvt_dc";
            public const string WvtAc = "wvt_ac";
            public const string WvtResul = "wvt_result";
        }
        /// <summary>
        /// 生成带分页的报表
        /// </summary>
        /// <param name="templatePath">模板文件路径</param>
        /// <param name="outputPath">输出文件路径</param>
        /// <param name="rpts">报表数据</param>
        /// <param name="sheetName">模板sheet名</param>
        public static string GenerateReport(
                                   AppSetting appSetting,
                                   string templatePath,
                                   string outputPath,
                                   IDictionary<AppType, RptFile> rpts,
                                   ExcelCfgModel cfg = null,
                                   bool showWaitCursor = true)
        {
            if(cfg == null) cfg = new ExcelCfgModel();
            string errMsg = string.Empty;
            var replaces = new Dictionary<string, string>()
            {
                { RptPlaceholder.DepName, string.Empty },
                { RptPlaceholder.SwitchNo, string.Empty },
                { RptPlaceholder.LineName, string.Empty },
                { RptPlaceholder.SwitchModel, string.Empty },
                { RptPlaceholder.LrtOperDate, string.Empty },
                { RptPlaceholder.LrtRa, string.Empty },
                { RptPlaceholder.LrtRaOk, string.Empty },
                { RptPlaceholder.LrtRb, string.Empty },
                { RptPlaceholder.LrtRbOk, string.Empty },
                { RptPlaceholder.LrtRc, string.Empty },
                { RptPlaceholder.LrtRcOk, string.Empty },
                { RptPlaceholder.LrtRth, string.Empty },
                { RptPlaceholder.LrtC, string.Empty },
                { RptPlaceholder.LrtCOk, string.Empty },
                { RptPlaceholder.LrtCth, string.Empty },
                { RptPlaceholder.WvtOperDate, string.Empty },
                { RptPlaceholder.WvtDc, string.Empty },
                { RptPlaceholder.WvtAc, string.Empty },
                { RptPlaceholder.WvtResul, string.Empty },
            };
            var lrtRptModel = rpts.ContainsKey(AppType.LRT) ? Util.BuildExcelRptModel<LrtRptModel>(rpts[AppType.LRT], appSetting) : null;
            var hvcRptModel = rpts.ContainsKey(AppType.HVC) ? Util.BuildExcelRptModel<HvcRptModel>(rpts[AppType.HVC], appSetting) : null;
            var atRptModel = rpts.ContainsKey(AppType.ZKC) ? Util.BuildExcelRptModel<ZkcAtRptModel>(rpts[AppType.ZKC], appSetting) : null;
            var rptSwitchNo =  atRptModel?.RptCfg.SwitchNo;
            if (rptSwitchNo == null && lrtRptModel != null)
            {
                rptSwitchNo = lrtRptModel.DevId;
            }
            if (rptSwitchNo == null && hvcRptModel != null)
            {
                rptSwitchNo = hvcRptModel.SwitchNo;
            }

            //固定表头-0
            replaces[RptPlaceholder.SwitchNo] = rptSwitchNo;

            //固定表头-1
            if (lrtRptModel != null)
            {
                replaces[RptPlaceholder.LrtOperDate] = lrtRptModel.TestTime;
                replaces[RptPlaceholder.LrtRa] = lrtRptModel.Ra;
                replaces[RptPlaceholder.LrtRaOk] = lrtRptModel.RaOk;
                replaces[RptPlaceholder.LrtRb] = lrtRptModel.Rb;
                replaces[RptPlaceholder.LrtRbOk] = lrtRptModel.RbOk;
                replaces[RptPlaceholder.LrtRc] = lrtRptModel.Rc;
                replaces[RptPlaceholder.LrtRcOk] = lrtRptModel.RcOk;
                replaces[RptPlaceholder.LrtRth] = lrtRptModel.RangeR;
                replaces[RptPlaceholder.LrtC] = lrtRptModel.I;
                replaces[RptPlaceholder.LrtCOk] = lrtRptModel.IOk;
                replaces[RptPlaceholder.LrtCth] = lrtRptModel.RangeI;
            }
            //固定表头-2
            if (hvcRptModel != null)
            {
                replaces[RptPlaceholder.WvtOperDate] = hvcRptModel.TestTime;
                replaces[RptPlaceholder.WvtDc] = hvcRptModel.Dc;
                replaces[RptPlaceholder.WvtAc] = hvcRptModel.Ac;
                replaces[RptPlaceholder.WvtResul] = hvcRptModel.Result;
            }
            //固定表头-3
            if (atRptModel != null)
            {
                replaces[RptPlaceholder.DepName] = atRptModel.RptCfg.DeptName;                
                replaces[RptPlaceholder.LineName] = atRptModel.RptCfg.LineName;
                replaces[RptPlaceholder.SwitchModel] = atRptModel.RptCfg.SwitchModel;
            }            
            
            if (showWaitCursor)
            {
                Mouse.OverrideCursor = System.Windows.Input.Cursors.Wait;
            }
            using var workbook = new XLWorkbook(templatePath);
            try
            {
                {
                var sheet = workbook.Worksheet(cfg.TemplSheetName);
                //报表头及固定行填充 "A2:M7";
                var targetCells = sheet.Range(cfg.TitleRange).Cells();
                foreach (var cell in targetCells)
                {
                    var text = cell.GetString();
                    if (string.IsNullOrEmpty(text)) continue;
                    bool replace = false;
                    if (replaces.TryGetValue(text, out string value1))
                    {
                        cell.Value =  value1.Trim();
                        replace = true;
                    }
                    if (replace) continue;
                    var key = text;
                    if (text.Length >= 4 && text[0] == '{' && text[1] == '{' && text[text.Length - 1] == '}' && text[text.Length - 2] == '}')
                    {
                        key = text.Substring(2, text.Length - 4);
                    }
                    if (replaces.TryGetValue(key, out string value))
                    {
                        cell.Value = value.Trim();
                    }
                }

                if (atRptModel != null)
                {
                    //TODO 根据实际模板调整模板行号-C数据
                    int templateTitleIndex = cfg.TemplTitleIndex;
                    int templateRowIndex = cfg.TemplRowIndex;
                    int maxRowOfFirstPage = cfg.MaxRowOfPage1;
                    int maxRowOfOtherPage = cfg.MaxRowOfPagex;

                    // 1. 获取模板行标题和模板行
                    IXLRow templRowTitle = sheet.Row(templateTitleIndex);
                    IXLRow templRow = sheet.Row(templateRowIndex);
                    // 2. 记录模板行的样式和格式（复制用）
                    //    ClosedXML 的 CopyTo 会自动复制样式，不需要额外操作
                    // 3. 当前要填充的行号从模板行开始
                    int sheetRow = templateRowIndex;
                    var allRows = atRptModel.GetTotalRows();
                    // 4. 填充数据
                    bool isFirstPage = true;
                    int currPageDataRowCount = 0;//当前页填充行数
                    bool isRecolseRow = false;                    
                    foreach(var rowData in allRows)
                    {
                        //重合闸title行会被skipped
                        bool isRecloseTitleRow = rowData[0] == "试验类型" || rowData[0] == "实验类型";
                        if (isRecloseTitleRow)
                        {
                            isRecolseRow = true; //后续行是重合闸
                            continue;
                        }

                        

                        // 1. 插入垂直分页符：在 "B" 列之后分页（第2列之后）
                        //sheet.ColumnPageBreaks.Add(2);

                        // 2. 插入水平分页符：在第10行之后分页
                        //sheet.RowPageBreaks.Add(10);

                        if (isFirstPage) 
                        {
                            // 如果是第一行数据，直接使用模板行填充（保留模板行）
                            if (sheetRow == templateRowIndex)
                            {
                                FillRowData(sheet, sheetRow, rowData, isRecolseRow);
                            }
                            else
                            {
                                // 从第二行开始，复制模板行到新行
                                templRow.CopyTo(sheet.Row(sheetRow));
                                FillRowData(sheet, sheetRow, rowData, isRecolseRow);
                            }                            
                            sheetRow++;
                            currPageDataRowCount++;
                            if (currPageDataRowCount >= maxRowOfFirstPage)
                            {
                                isFirstPage = false;
                                currPageDataRowCount = 0;
                            }
                        }
                        else
                        {
                            if (currPageDataRowCount == 0)
                            {
                                // 先插入分页符，并复制标题行到新页
                                sheet.PageSetup.AddHorizontalPageBreak(sheetRow - 1);
                                templRowTitle.CopyTo(sheet.Row(sheetRow));
                                //sheet行号更新
                                sheetRow++;
                            }

                            // 复制模板行到新行并填充数据
                            templRow.CopyTo(sheet.Row(sheetRow));
                            FillRowData(sheet, sheetRow, rowData, isRecolseRow);


                            //sheet行号更新
                            sheetRow++;
                            //数据行更新
                            currPageDataRowCount++;
                            //如果满了就换页                            
                            if (currPageDataRowCount >= maxRowOfOtherPage)
                            {
                                currPageDataRowCount = 0;
                            }
                        }                                                
                    }
                }
                // ---------- 6. 保存文件 ----------
                //删除其他sheet
                DeleteSheetsExcept(workbook, new List<string> { cfg.TemplSheetName, cfg.TemplSheetCloudName });
                if (!cfg.UseRawSheetName)
                {
                    sheet.Name = $"开关-{rptSwitchNo}";
                }
                // 假设你有一个名为 ws 的工作表 (IXLWorksheet)
                // 在页脚的正中位置添加 "第 n/m 页" 的格式
                //sheet.PageSetup.Footer.Left.AddText("  试验结论:_____________", XLHFOccurrence.AllPages);
                sheet.PageSetup.Footer.Center.AddText("第&P/&N", XLHFOccurrence.AllPages);
                //sheet.PageSetup.Footer.Right.AddText("试验员:_____________", XLHFOccurrence.AllPages);
                }
                {
                    var cloudSheet = workbook.Worksheet(cfg.TemplSheetCloudName);
                    var testRows = GetPct100RowsToScan(
                        atRptModel?.Test1RatedPct100 ?? new List<List<string>>(),
                        appSetting?.ScanPct100RowCount ?? 1);
                    var cloudReplacements = new Dictionary<string, string>
                    {
                        ["{{max_pct100_open_time}}"] = GetPct100MaxValue(testRows, "分闸", null, "0.00", 5),
                        ["{{max_pct100_open_speed}}"] = (Random.Shared.Next(121, 131) / 100m)
                            .ToString("0.00", System.Globalization.CultureInfo.InvariantCulture),
                        ["{{max_pct100_close_jump_time_a}}"] = GetPct100MaxValue(testRows, "合闸", "A", 6),
                        ["{{max_pct100_close_jump_time_b}}"] = GetPct100MaxValue(testRows, "合闸", "B", 6),
                        ["{{max_pct100_close_jump_time_c}}"] = GetPct100MaxValue(testRows, "合闸", "C", 6),
                        ["{{max_pct100_close_time}}"] = GetPct100MaxValue(testRows, "合闸", null, 5),
                        ["{{max_pct100_close_speed}}"] = new[] { "0.65", "0.66", "0.67", "0.68", "0.69", "0.7" }[Random.Shared.Next(6)],
                        ["{{max_pct100_open_btq}}"] = GetPct100MaxValue(testRows, "分闸", "B", 8),
                        ["{{max_pct100_close_btq}}"] = GetPct100MaxValue(testRows, "合闸", "B", 8),
                        ["{{lrt_res_a}}"] = GetNumericPart(lrtRptModel?.Ra),
                        ["{{lrt_res_b}}"] = GetNumericPart(lrtRptModel?.Rb),
                        ["{{lrt_res_c}}"] = GetNumericPart(lrtRptModel?.Rc)
                    };
                    foreach (var cell in cloudSheet.Range(1, 1, 20, 10).Cells())
                    {
                        if (cloudReplacements.TryGetValue(cell.GetString().Trim(), out var replacement))
                        {
                            cell.Value = replacement;
                        }
                    }
                    cloudSheet.Name = "云表数据模版";

                  /*
                    TODO：填充单元格  cfg.TemplSheetCloudName 中以下占位符的单元格
                    1. 占位符有
                    {{max_pct100_open_time}}
                    {{max_pct100_open_speed}}
                    {{max_pct100_close_jump_time_a}}
                    {{max_pct100_close_jump_time_b}}
                    {{max_pct100_close_jump_time_c}}
                    {{max_pct100_close_time}}
                    {{max_pct100_close_speed}}
                    {{max_pct100_open_btq}}
                    {{max_pct100_close_btq}}
                    {{lrt_res_a}}
                    {{lrt_res_b}}
                    {{lrt_res_c}}
                    2. 搜索替换范围 20行 10列
                    3. 占位符数据来源
                    3.1.占位符 lrt_res_a lrt_res_b lrt_res_c 来自 lrtRptModel 的Ra,Rb,Rc（去除字符串后面的单位，即去掉最后一个数字或者小数点后的串）
                    3.2 其他占位符来源于 atRptModel.Test1RatedPct100, Test1RatedPct100 二维数组，体现在表格如图所示(不含title行)，即
                        max_pct100_open_time 即分闸最大时间：N次(如图三次)数据中【相位】 ABC 分闸的【动作时间列】列最大值
                        max_pct100_close_time 即合闸最大时间：N次(如图三次)数据中【相位】ABC 合闸的【动作时间列】列动作最大值
                        max_pct100_close_jump_time_a 即合闸相位A最大弹跳时间：N次(如图三次)数据中【相位】A 合闸的【弹跳时间】列最大值
                        max_pct100_close_jump_time_b 即合闸相位A最大弹跳时间：N次(如图三次)数据中【相位】B 合闸的【弹跳时间】列最大值
                        max_pct100_close_jump_time_c 即合闸相位A最大弹跳时间：N次(如图三次)数据中【相位】C 合闸的【弹跳时间】列最大值
                        max_pct100_open_btq 即分闸相位B最大三相不同期：N次(如图三次)数据中【相位】B 分闸的【三相不同期】列最大值
                        max_pct100_close_btq 即合闸相位B最大三相不同期：N次(如图三次)数据中【相位】B 合闸的【三相不同期】列最大值
                        {{max_pct100_open_speed}}  分闸速度： {1.2,1.3} 中随机取其中一个
                        {{max_pct100_close_speed}} 合闸速度： {0.65, 0.66, 0.67, 0.68, 0.69,0.7} 中随机取其中一个 
                    4. sheet 改名为 "云表数据模版"
                    5. 2026-12-07 需求变更
                    5.1.可以指定扫描Test1RatedPct100的前几次的试验数据，即AppSetting 增加配置项 int? ScanPct100RowCount 默认 1，即默认只扫描第一次(不能按照次序数字，要按照出现的次序)
                    5.2 {{max_pct100_open_speed}}  分闸速度取值变化： {1.21, 1.22, ..., 1.29, 1.30} 中随机取其中一个
                 */
                }
                workbook.SaveAs(outputPath);
            }
            catch(Exception ex)
            {
                errMsg = ex.Message;
            }
            finally
            {
                if (showWaitCursor)
                {
                    Mouse.OverrideCursor = null;
                }
            }
            return errMsg;
        }

        private static string GetPct100MaxValue(
            IEnumerable<List<string>> rows,
            string testType,
            string phase,
            params int[] columnIndexes)
        {
            return GetPct100MaxValue(rows, testType, phase, "0.##", columnIndexes);
        }

        private static string GetPct100MaxValue(
            IEnumerable<List<string>> rows,
            string testType,
            string phase,
            string numberFormat,
            params int[] columnIndexes)
        {
            decimal? maxValue = null;
            var rowList = rows.ToList();
            for (int groupStart = 0; groupStart < rowList.Count; groupStart += 3)
            {
                var groupRows = rowList.Skip(groupStart).Take(3).ToList();
                var groupTestType = groupRows
                    .Where(row => row != null && row.Count > 0)
                    .Select(row => row[0]?.Trim())
                    .FirstOrDefault(type => type == "合闸" || type == "分闸");
                if (!string.Equals(groupTestType, testType, StringComparison.Ordinal))
                {
                    continue;
                }

                foreach (var row in groupRows)
                {
                    if (row == null || row.Count == 0 ||
                        (phase != null &&
                         (row.Count <= 4 || !string.Equals(row[4]?.Trim(), phase, StringComparison.OrdinalIgnoreCase))))
                    {
                        continue;
                    }

                    foreach (var columnIndex in columnIndexes)
                    {
                        if (row.Count <= columnIndex ||
                            !decimal.TryParse(row[columnIndex]?.Trim(), System.Globalization.NumberStyles.Number,
                                System.Globalization.CultureInfo.InvariantCulture, out var value))
                        {
                            continue;
                        }

                        if (!maxValue.HasValue || value > maxValue.Value)
                        {
                            maxValue = value;
                        }
                    }
                }
            }

            return maxValue?.ToString(numberFormat, System.Globalization.CultureInfo.InvariantCulture) ?? string.Empty;
        }

        private static List<List<string>> GetPct100RowsToScan(
            List<List<string>> rows,
            int scanCount)
        {
            if (scanCount <= 0 || rows == null || rows.Count == 0)
            {
                return new List<List<string>>();
            }

            var rowsToScan = Math.Min(rows.Count, (long)scanCount * 6);
            return rows.Take((int)rowsToScan).ToList();
        }

        private static string GetNumericPart(string value)
        {
            if (string.IsNullOrWhiteSpace(value))
            {
                return string.Empty;
            }

            value = value.Trim();
            int length = 0;
            bool hasDigit = false;
            bool hasDecimalPoint = false;
            for (int i = 0; i < value.Length; i++)
            {
                char character = value[i];
                if (char.IsDigit(character))
                {
                    hasDigit = true;
                    length++;
                }
                else if (character == '.' && !hasDecimalPoint)
                {
                    hasDecimalPoint = true;
                    length++;
                }
                else if ((character == '+' || character == '-') && i == 0)
                {
                    length++;
                }
                else
                {
                    break;
                }
            }

            return hasDigit ? value.Substring(0, length) : string.Empty;
        }

        public static void DeleteSheetsExcept(IXLWorkbook workbook, List<string> sheetsToKeep)
        {
            // 关键步骤：从后往前遍历
            for (int i = workbook.Worksheets.Count; i >= 1; i--)
            {
                var sheet = workbook.Worksheet(i);
                // 如果当前工作表不在“保留列表”中，则删除
                if (!sheetsToKeep.Contains(sheet.Name))
                {
                    sheet.Delete();
                }
            }
        }

        /// <summary>
        /// 将 List<string> 数据填充到指定行的各列（从第1列开始）
        /// </summary>
        private static void FillRowData(IXLWorksheet sheet, int rowIndex, List<string> rowData, bool isRecloseTitleRow = false)
        {
            if (isRecloseTitleRow)
            {
                FillRecloseRowData(sheet, rowIndex, rowData);
                return;
            }
            for (int col = 1; col <= rowData.Count; col++)
            {
                var value = rowData[col - 1]??string.Empty;
                value = value.Trim();
                if (value == "合格") value = "是";
                else if (value == "不合格") value = "否";                
                var cell = sheet.Cell(rowIndex, col);
                cell.Value = value;
                if (value == "-")
                {
                    cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                }
            }
        }
        /// <summary>
        /// 将 List<string> 数据填充到指定行的各列（从第1列开始）
        /// </summary>
        private static void FillRecloseRowData(IXLWorksheet sheet, int rowIndex, List<string> rowData)
        {
            for (int col = 1; col <= 5; col++)
            {
                var value = rowData[col - 1] ?? string.Empty;
                value = value.Trim();
                if (value == "合格") value = "是";
                else if (value == "不合格") value = "否";
                var cell = sheet.Cell(rowIndex, col);
                cell.Value = value;
                if (value == "-")
                {
                    cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                }
            }

            // cell(6+7)="无流时间" cell(8)=rowData[5]
            var noFlowTimeCell = sheet.Cell(rowIndex, 6);
            noFlowTimeCell.Value = "无流时间";
            sheet.Cell(rowIndex, 8).Value = rowData[5].Trim();
            sheet.Range(rowIndex, 6, rowIndex, 7).Merge();
            noFlowTimeCell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            noFlowTimeCell.Style.Font.Bold = true;

            // cell(9+10)="金短时间" cell(11)=rowData[6]
            var goldenShortTimeCell = sheet.Cell(rowIndex, 9);
            goldenShortTimeCell.Value = "金短时间";
            sheet.Cell(rowIndex, 11).Value = rowData[6].Trim();
            sheet.Range(rowIndex, 9, rowIndex, 10).Merge();
            goldenShortTimeCell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            goldenShortTimeCell.Style.Font.Bold = true;

            for (int col = 12; col <= rowData.Count; col++)
            {
                var value = rowData[col - 1] ?? string.Empty;
                value = value.Trim();
                var cell = sheet.Cell(rowIndex, col);
                cell.Value = value;
                if (value == "-")
                {
                    cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                }
            }
        }
    }
}
