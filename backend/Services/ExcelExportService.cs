using OfficeOpenXml;
using WordToExcel.Models;

namespace WordToExcel.Services
{
    public interface IExcelExportService
    {
        Task<byte[]> ExportToExcelAsync(List<Models.ExcelRow> rows, string fileName);
        Task<byte[]> ExportFromExportDataAsync(ExportData exportData, string fileName);
    }

    public class ExcelExportService : IExcelExportService
    {
        public async Task<byte[]> ExportToExcelAsync(List<Models.ExcelRow> rows, string fileName)
        {
            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;

            using (var package = new ExcelPackage())
            {
                var worksheet = package.Workbook.Worksheets.Add("标题内容");

                var headers = new[] { "一级标题", "二级标题", "三级标题", "四级标题", "五级标题", "六级标题", "内容" };

                for (int i = 0; i < headers.Length; i++)
                {
                    worksheet.Cells[1, i + 1].Value = headers[i];
                    SetHeaderStyle(worksheet.Cells[1, i + 1]);
                }

                for (int i = 0; i < rows.Count; i++)
                {
                    var row = rows[i];
                    worksheet.Cells[i + 2, 1].Value = row.Level1;
                    worksheet.Cells[i + 2, 2].Value = row.Level2;
                    worksheet.Cells[i + 2, 3].Value = row.Level3;
                    worksheet.Cells[i + 2, 4].Value = row.Level4;
                    worksheet.Cells[i + 2, 5].Value = row.Level5;
                    worksheet.Cells[i + 2, 6].Value = row.Level6;
                    worksheet.Cells[i + 2, 7].Value = row.Content;
                }

                worksheet.Columns.AutoFit();

                return await Task.FromResult(package.GetAsByteArray());
            }
        }

        public async Task<byte[]> ExportFromExportDataAsync(ExportData exportData, string fileName)
        {
            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;

            using (var package = new ExcelPackage())
            {
                var worksheet = package.Workbook.Worksheets.Add("标题内容");

                if (exportData.Rows == null || exportData.Rows.Count == 0)
                {
                    worksheet.Cells[1, 1].Value = "无数据";
                    return await Task.FromResult(package.GetAsByteArray());
                }

                // 1. 写表头
                int col = 1;
                foreach (var header in exportData.ParentHeaders)
                {
                    worksheet.Cells[1, col].Value = header;
                    SetHeaderStyle(worksheet.Cells[1, col]);
                    col++;
                }
                foreach (var header in exportData.DynamicHeaders)
                {
                    worksheet.Cells[1, col].Value = header;
                    SetHeaderStyle(worksheet.Cells[1, col]);
                    col++;
                }

                // 2. 写数据行
                for (int rowIdx = 0; rowIdx < exportData.Rows.Count; rowIdx++)
                {
                    var row = exportData.Rows[rowIdx];
                    int dataCol = 1;

                    // 写父级值
                    foreach (var val in row.ParentValues)
                    {
                        worksheet.Cells[rowIdx + 2, dataCol].Value = val;
                        dataCol++;
                    }

                    // 写动态列值
                    foreach (var header in exportData.DynamicHeaders)
                    {
                        var val = row.DynamicValues.ContainsKey(header) ? row.DynamicValues[header] : "";
                        worksheet.Cells[rowIdx + 2, dataCol].Value = val;
                        dataCol++;
                    }
                }

                // 3. 合并同级同名的单元格
                MergeSameCells(worksheet, exportData);

                // 4. 自动调整列宽
                worksheet.Columns.AutoFit();

                return await Task.FromResult(package.GetAsByteArray());
            }
        }

        /// <summary>
        /// 合并父级列中相同值的连续单元格
        /// </summary>
        private void MergeSameCells(ExcelWorksheet worksheet, ExportData exportData)
        {
            int totalRows = exportData.Rows.Count;
            if (totalRows <= 1) return;

            int parentColCount = exportData.ParentHeaders.Count;

            for (int col = 0; col < parentColCount; col++)
            {
                int mergeStart = 0;
                string lastValue = exportData.Rows[0].ParentValues.Count > col
                    ? exportData.Rows[0].ParentValues[col] : "";

                for (int row = 1; row < totalRows; row++)
                {
                    string currentValue = exportData.Rows[row].ParentValues.Count > col
                        ? exportData.Rows[row].ParentValues[col] : "";

                    if (currentValue != lastValue)
                    {
                        // 合并从 mergeStart 到 row-1
                        if (row - 1 > mergeStart)
                        {
                            worksheet.Cells[mergeStart + 2, col + 1, row, col + 1].Merge = true;
                            worksheet.Cells[mergeStart + 2, col + 1].Style.VerticalAlignment = OfficeOpenXml.Style.ExcelVerticalAlignment.Center;
                        }
                        mergeStart = row;
                        lastValue = currentValue;
                    }
                }

                // 处理最后一组
                if (totalRows - 1 > mergeStart)
                {
                    worksheet.Cells[mergeStart + 2, col + 1, totalRows + 1, col + 1].Merge = true;
                    worksheet.Cells[mergeStart + 2, col + 1].Style.VerticalAlignment = OfficeOpenXml.Style.ExcelVerticalAlignment.Center;
                }
            }
        }

        private void SetHeaderStyle(ExcelRange cell)
        {
            cell.Style.Font.Bold = true;
            cell.Style.Fill.PatternType = OfficeOpenXml.Style.ExcelFillStyle.Solid;
            cell.Style.Fill.BackgroundColor.SetColor(System.Drawing.Color.LightBlue);
            cell.Style.HorizontalAlignment = OfficeOpenXml.Style.ExcelHorizontalAlignment.Center;
        }
    }
}