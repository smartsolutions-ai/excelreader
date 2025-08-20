using excelreader.Models;
using excelreader.Repositories;
using System.Data;
using Newtonsoft.Json;

namespace excelreader.Services
{
    public class ExcelDataService : IExcelDataService
    {
        private readonly IExcelDataRepository _repository;
        private readonly ILogger<ExcelDataService> _logger;

        public ExcelDataService(
            IExcelDataRepository repository,
            ILogger<ExcelDataService> logger)
        {
            _repository = repository;
            _logger = logger;
        }

        public async Task<DataTable> ReadExcelFileAsync(string filePath, int sheetIndex = 0)
        {
            try
            {
                // Validate file first
                if (!await _repository.ValidateExcelFileAsync(filePath))
                {
                    throw new InvalidOperationException($"Invalid Excel file: {filePath}");
                }

                var dataTable = await _repository.ReadExcelFileAsync(filePath, sheetIndex);
                _logger.LogInformation("Successfully read Excel file: {FilePath}", filePath);
                return dataTable;
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error in service layer reading Excel file: {FilePath}", filePath);
                throw;
            }
        }

        public async Task<DataTable> ReadExcelFileWithOptionsAsync(ExcelReadRequest request)
        {
            try
            {
                // Validate file first
                if (!await _repository.ValidateExcelFileAsync(request.FilePath))
                {
                    throw new InvalidOperationException($"Invalid Excel file: {request.FilePath}");
                }

                // Validate request parameters
                if (request.SheetIndex < 0)
                {
                    throw new ArgumentException("Sheet index cannot be negative");
                }

                if (request.StartRow < 0)
                {
                    throw new ArgumentException("Start row cannot be negative");
                }

                if (request.MaxRows < 0)
                {
                    throw new ArgumentException("Max rows cannot be negative");
                }

                var dataTable = await _repository.ReadExcelFileWithOptionsAsync(request);
                _logger.LogInformation("Successfully read Excel file with options: {FilePath}", request.FilePath);
                return dataTable;
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error in service layer reading Excel file with options: {FilePath}", request.FilePath);
                throw;
            }
        }

        public async Task<List<string>> GetSheetNamesAsync(string filePath)
        {
            try
            {
                if (!await _repository.ValidateExcelFileAsync(filePath))
                {
                    throw new InvalidOperationException($"Invalid Excel file: {filePath}");
                }

                var sheetNames = await _repository.GetSheetNamesAsync(filePath);
                _logger.LogInformation("Retrieved {Count} sheet names from: {FilePath}", sheetNames.Count, filePath);
                return sheetNames;
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error in service layer getting sheet names: {FilePath}", filePath);
                throw;
            }
        }

        public async Task<ExcelFileInfo> GetFileInfoAsync(string filePath)
        {
            try
            {
                if (!await _repository.ValidateExcelFileAsync(filePath))
                {
                    throw new InvalidOperationException($"Invalid Excel file: {filePath}");
                }

                var fileInfo = await _repository.GetFileInfoAsync(filePath);
                _logger.LogInformation("Retrieved file info for: {FileName}", fileInfo.FileName);
                return fileInfo;
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error in service layer getting file info: {FilePath}", filePath);
                throw;
            }
        }

        public async Task<bool> ValidateExcelFileAsync(string filePath)
        {
            try
            {
                var isValid = await _repository.ValidateExcelFileAsync(filePath);
                _logger.LogInformation("File validation result for {FilePath}: {IsValid}", filePath, isValid);
                return isValid;
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error in service layer validating file: {FilePath}", filePath);
                throw;
            }
        }

        public async Task<DataTable> ReadSpecificRangeAsync(string filePath, int sheetIndex, int startRow, int endRow, int startCol, int endCol)
        {
            try
            {
                if (!await _repository.ValidateExcelFileAsync(filePath))
                {
                    throw new InvalidOperationException($"Invalid Excel file: {filePath}");
                }

                if (startRow < 0 || endRow < startRow || startCol < 0 || endCol < startCol)
                {
                    throw new ArgumentException("Invalid range parameters");
                }

                var dataTable = await _repository.ReadSpecificRangeAsync(filePath, sheetIndex, startRow, endRow, startCol, endCol);
                _logger.LogInformation("Successfully read specific range from: {FilePath}", filePath);
                return dataTable;
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error in service layer reading specific range: {FilePath}", filePath);
                throw;
            }
        }

        public async Task<List<ExcelData>> ConvertToExcelDataListAsync(DataTable dataTable, string fileName)
        {
            return await Task.Run(() =>
            {
                try
                {
                    var excelDataList = new List<ExcelData>();
                    var importDate = DateTime.Now;

                    foreach (DataRow row in dataTable.Rows)
                    {
                        var excelData = new ExcelData
                        {
                            ImportDate = importDate,
                            FileName = fileName
                        };

                        // Map columns dynamically (up to 10 columns)
                        for (int i = 0; i < Math.Min(dataTable.Columns.Count, 10); i++)
                        {
                            var columnName = $"Column{i + 1}";
                            var property = typeof(ExcelData).GetProperty(columnName);
                            if (property != null)
                            {
                                property.SetValue(excelData, row[i]?.ToString());
                            }
                        }

                        excelDataList.Add(excelData);
                    }

                    _logger.LogInformation("Converted {Count} rows to ExcelData objects", excelDataList.Count);
                    return excelDataList;
                }
                catch (Exception ex)
                {
                    _logger.LogError(ex, "Error converting DataTable to ExcelData list");
                    throw;
                }
            });
        }

        public async Task<DataTable> FilterDataByColumnValueAsync(DataTable dataTable, string columnName, string filterValue)
        {
            return await Task.Run(() =>
            {
                try
                {
                    if (!dataTable.Columns.Contains(columnName))
                    {
                        throw new ArgumentException($"Column '{columnName}' not found in DataTable");
                    }

                    var filteredRows = dataTable.AsEnumerable()
                        .Where(row => row[columnName]?.ToString()?.Contains(filterValue, StringComparison.OrdinalIgnoreCase) == true)
                        .ToArray();

                    var filteredTable = dataTable.Clone();
                    foreach (var row in filteredRows)
                    {
                        filteredTable.ImportRow(row);
                    }

                    _logger.LogInformation("Filtered data by column '{ColumnName}' with value '{FilterValue}': {RowCount} rows", 
                        columnName, filterValue, filteredTable.Rows.Count);
                    return filteredTable;
                }
                catch (Exception ex)
                {
                    _logger.LogError(ex, "Error filtering data by column value");
                    throw;
                }
            });
        }

        public async Task<DataTable> SortDataByColumnAsync(DataTable dataTable, string columnName, bool ascending = true)
        {
            return await Task.Run(() =>
            {
                try
                {
                    if (!dataTable.Columns.Contains(columnName))
                    {
                        throw new ArgumentException($"Column '{columnName}' not found in DataTable");
                    }

                    var sortedRows = ascending
                        ? dataTable.AsEnumerable().OrderBy(row => row[columnName])
                        : dataTable.AsEnumerable().OrderByDescending(row => row[columnName]);

                    var sortedTable = dataTable.Clone();
                    foreach (var row in sortedRows)
                    {
                        sortedTable.ImportRow(row);
                    }

                    _logger.LogInformation("Sorted data by column '{ColumnName}' in {Order} order", 
                        columnName, ascending ? "ascending" : "descending");
                    return sortedTable;
                }
                catch (Exception ex)
                {
                    _logger.LogError(ex, "Error sorting data by column");
                    throw;
                }
            });
        }

        public async Task<Dictionary<string, int>> GetColumnStatisticsAsync(DataTable dataTable)
        {
            return await Task.Run(() =>
            {
                try
                {
                    var statistics = new Dictionary<string, int>();

                    foreach (DataColumn column in dataTable.Columns)
                    {
                        var nonNullCount = dataTable.AsEnumerable()
                            .Count(row => row[column] != null && !string.IsNullOrEmpty(row[column].ToString()));
                        
                        statistics[column.ColumnName] = nonNullCount;
                    }

                    _logger.LogInformation("Generated column statistics for {ColumnCount} columns", statistics.Count);
                    return statistics;
                }
                catch (Exception ex)
                {
                    _logger.LogError(ex, "Error generating column statistics");
                    throw;
                }
            });
        }

        // SIMPLE: Convert DataTable to basic JSON - column headers as props, cell values as values
        public async Task<List<Dictionary<string, object>>> ReadExcelFileAsJsonAsync(string filePath, int sheetIndex = 0)
        {
            try
            {
                var dataTable = await ReadExcelFileAsync(filePath, sheetIndex);
                
                // Simple conversion: each row becomes a JSON object
                var jsonData = new List<Dictionary<string, object>>();
                
                foreach (DataRow row in dataTable.Rows)
                {
                    var rowData = new Dictionary<string, object>();
                    foreach (DataColumn col in dataTable.Columns)
                    {
                        rowData[col.ColumnName] = row[col]?.ToString() ?? "";
                    }
                    jsonData.Add(rowData);
                }

                _logger.LogInformation("Converted Excel data to simple JSON: {RowCount} rows", jsonData.Count);
                return jsonData;
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error converting Excel data to JSON format");
                throw;
            }
        }

        // NEW: Convert DataTable to JSON string
        public async Task<string> ReadExcelFileAsJsonStringAsync(string filePath, int sheetIndex = 0)
        {
            try
            {
                var jsonData = await ReadExcelFileAsJsonAsync(filePath, sheetIndex);
                var jsonString = JsonConvert.SerializeObject(jsonData, Formatting.Indented);
                
                _logger.LogInformation("Serialized Excel data to JSON string: {FilePath}", filePath);
                return jsonString;
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error serializing Excel data to JSON string");
                throw;
            }
        }

        // SIMPLE: Convert DataTable to basic JSON with options
        public async Task<List<Dictionary<string, object>>> ReadExcelFileAsJsonWithOptionsAsync(ExcelReadRequest request)
        {
            try
            {
                var dataTable = await ReadExcelFileWithOptionsAsync(request);
                
                // Simple conversion: each row becomes a JSON object
                var jsonData = new List<Dictionary<string, object>>();
                
                foreach (DataRow row in dataTable.Rows)
                {
                    var rowData = new Dictionary<string, object>();
                    foreach (DataColumn col in dataTable.Columns)
                    {
                        rowData[col.ColumnName] = row[col]?.ToString() ?? "";
                    }
                    jsonData.Add(rowData);
                }

                _logger.LogInformation("Converted Excel data to simple JSON with options: {RowCount} rows", jsonData.Count);
                return jsonData;
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error converting Excel data to JSON format with options");
                throw;
            }
        }


    }
} 