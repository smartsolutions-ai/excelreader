using excelreader.Models;
using System.Data;

namespace excelreader.Services
{
    public interface IExcelDataService
    {
        Task<DataTable> ReadExcelFileAsync(string filePath, int sheetIndex = 0);
        Task<DataTable> ReadExcelFileWithOptionsAsync(ExcelReadRequest request);
        Task<List<string>> GetSheetNamesAsync(string filePath);
        Task<ExcelFileInfo> GetFileInfoAsync(string filePath);
        Task<bool> ValidateExcelFileAsync(string filePath);
        Task<DataTable> ReadSpecificRangeAsync(string filePath, int sheetIndex, int startRow, int endRow, int startCol, int endCol);
        Task<List<ExcelData>> ConvertToExcelDataListAsync(DataTable dataTable, string fileName);
        Task<DataTable> FilterDataByColumnValueAsync(DataTable dataTable, string columnName, string filterValue);
        Task<DataTable> SortDataByColumnAsync(DataTable dataTable, string columnName, bool ascending = true);
        Task<Dictionary<string, int>> GetColumnStatisticsAsync(DataTable dataTable);
        
        // SIMPLE JSON methods
        Task<List<Dictionary<string, object>>> ReadExcelFileAsJsonAsync(string filePath, int sheetIndex = 0);
        Task<string> ReadExcelFileAsJsonStringAsync(string filePath, int sheetIndex = 0);
        Task<List<Dictionary<string, object>>> ReadExcelFileAsJsonWithOptionsAsync(ExcelReadRequest request);
    }
} 