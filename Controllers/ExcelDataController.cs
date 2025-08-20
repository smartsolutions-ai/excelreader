using Microsoft.AspNetCore.Mvc;
using excelreader.Services;
using excelreader.Models;

namespace excelreader.Controllers
{
    [ApiController]
    [Route("api/[controller]")]
    public class ExcelDataController : ControllerBase
    {
        private readonly IExcelDataService _service;
        private readonly ILogger<ExcelDataController> _logger;

        public ExcelDataController(IExcelDataService service, ILogger<ExcelDataController> logger)
        {
            _service = service;
            _logger = logger;
        }

        // GET: api/exceldata/read-json
        [HttpGet("read-json")]
        public async Task<ActionResult<ApiResponse<List<Dictionary<string, object>>>>> ReadExcelFileAsJson([FromQuery] string filePath, [FromQuery] int sheetIndex = 0)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(filePath))
                {
                    return BadRequest(new ApiResponse<List<Dictionary<string, object>>>
                    {
                        Success = false,
                        Message = "File path is required",
                        Data = null
                    });
                }

                var data = await _service.ReadExcelFileAsJsonAsync(filePath, sheetIndex);
                
                return Ok(new ApiResponse<List<Dictionary<string, object>>>
                {
                    Success = true,
                    Message = $"Successfully read Excel file: {filePath}",
                    Data = data,
                    TotalCount = data.Count
                });
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error reading Excel file: {FilePath}", filePath);
                return StatusCode(500, new ApiResponse<List<Dictionary<string, object>>>
                {
                    Success = false,
                    Message = $"Error reading Excel file: {ex.Message}",
                    Data = null
                });
            }
        }
    }
} 