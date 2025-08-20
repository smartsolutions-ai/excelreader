using excelreader.Models;
using System.Data;

namespace excelreader.Repositories
{
    public interface IExcelDataRepository
    {
        Task<DataTable> ReadExcelFileAsync(string filePath, int sheetIndex = 0);
        Task<DataTable> ReadExcelFileWithOptionsAsync(ExcelReadRequest request);
        Task<List<string>> GetSheetNamesAsync(string filePath);
        Task<ExcelFileInfo> GetFileInfoAsync(string filePath);
        Task<bool> ValidateExcelFileAsync(string filePath);
        Task<DataTable> ReadSpecificRangeAsync(string filePath, int sheetIndex, int startRow, int endRow, int startCol, int endCol);
    }
} 