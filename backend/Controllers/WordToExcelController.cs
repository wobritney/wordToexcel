using Microsoft.AspNetCore.Mvc;
using WordToExcel.Models;
using WordToExcel.Services;

namespace WordToExcel.Controllers
{
    [ApiController]
    [Route("api/[controller]")]
    public class WordToExcelController : ControllerBase
    {
        private readonly IWordParserService _wordParserService;
        private readonly IExcelExportService _excelExportService;
        private readonly ILogger<WordToExcelController> _logger;

        public WordToExcelController(
            IWordParserService wordParserService,
            IExcelExportService excelExportService,
            ILogger<WordToExcelController> logger)
        {
            _wordParserService = wordParserService;
            _excelExportService = excelExportService;
            _logger = logger;
        }

        [HttpPost("parse")]
        public async Task<IActionResult> ParseWordDocument(IFormFile file)
        {
            if (file == null || file.Length == 0)
            {
                return BadRequest(new { message = "请上传有效的Word文档" });
            }

            if (!file.FileName.EndsWith(".docx", StringComparison.OrdinalIgnoreCase))
            {
                return BadRequest(new { message = "只支持.docx格式的Word文档" });
            }

            try
            {
                using (var stream = file.OpenReadStream())
                {
                    var result = await _wordParserService.ParseWordDocumentAsync(stream, file.FileName);
                    return Ok(result);
                }
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "解析Word文档时出错");
                return StatusCode(500, new { message = $"解析Word文档时出错: {ex.Message}" });
            }
        }

        [HttpPost("export")]
        public async Task<IActionResult> ExportToExcel([FromBody] ExportRequest request)
        {
            if (request.ExportData == null || request.ExportData.Rows == null || request.ExportData.Rows.Count == 0)
            {
                return BadRequest(new { message = "没有可导出的数据" });
            }

            try
            {
                var excelBytes = await _excelExportService.ExportFromExportDataAsync(request.ExportData, request.FileName);
                var fileName = $"{Path.GetFileNameWithoutExtension(request.FileName)}.xlsx";

                return File(excelBytes, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", fileName);
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "导出Excel时出错");
                return StatusCode(500, new { message = $"导出Excel时出错: {ex.Message}" });
            }
        }

        [HttpPost("parse-and-export")]
        public async Task<IActionResult> ParseAndExport(IFormFile file)
        {
            if (file == null || file.Length == 0)
            {
                return BadRequest(new { message = "请上传有效的Word文档" });
            }

            if (!file.FileName.EndsWith(".docx", StringComparison.OrdinalIgnoreCase))
            {
                return BadRequest(new { message = "只支持.docx格式的Word文档" });
            }

            try
            {
                using (var stream = file.OpenReadStream())
                {
                    var parsedResult = await _wordParserService.ParseWordDocumentAsync(stream, file.FileName);

                    if (parsedResult.ExportData == null || parsedResult.ExportData.Rows == null || parsedResult.ExportData.Rows.Count == 0)
                    {
                        return BadRequest(new { message = "文档中没有找到标题内容" });
                    }

                    var excelBytes = await _excelExportService.ExportFromExportDataAsync(parsedResult.ExportData, file.FileName);
                    var fileName = $"{Path.GetFileNameWithoutExtension(file.FileName)}.xlsx";

                    return File(excelBytes, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", fileName);
                }
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "解析并导出时出错");
                return StatusCode(500, new { message = $"解析并导出时出错: {ex.Message}" });
            }
        }
    }

    public class ExportRequest
    {
        public string FileName { get; set; } = string.Empty;
        public ExportData ExportData { get; set; } = new ExportData();
    }
}