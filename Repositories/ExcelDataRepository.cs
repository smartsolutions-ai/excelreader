using Aspose.Cells;
using excelreader.Models;
using System.Data;

namespace excelreader.Repositories
{
    public class ExcelDataRepository : IExcelDataRepository
    {
        private readonly ILogger<ExcelDataRepository> _logger;

        public ExcelDataRepository(ILogger<ExcelDataRepository> logger)
        {
            _logger = logger;
        }

        public async Task<DataTable> ReadExcelFileAsync(string filePath, int sheetIndex = 0)
        {
            return await Task.Run(() =>
            {
                try
                {
                    _logger.LogInformation("Reading Excel file: {FilePath}, Sheet: {SheetIndex}", filePath, sheetIndex);

                    // Load the Excel file into a Workbook object
                    Workbook workbook = new Workbook(filePath);

                    // Get the specified worksheet
                    Worksheet worksheet = workbook.Worksheets[sheetIndex];

                    // Create a DataTable to hold the data
                    DataTable dataTable = new DataTable();

                    // Read complex headers from first row
                    Cells cells = worksheet.Cells;
                    System.Data.DataColumn column;
                    
                    // Create columns with proper header names from first row
                    for (int i = 0; i < cells.MaxDataColumn + 1; i++)
                    {
                        column = new System.Data.DataColumn();
                        column.DataType = System.Type.GetType("System.String");
                        
                        // Get the header value from first row
                        var headerValue = cells[0, i].Value?.ToString();
                        
                        // If header is empty or null, try to get from merged cells or use a descriptive name
                        if (string.IsNullOrWhiteSpace(headerValue))
                        {
                            // Try to infer header from context or use descriptive name
                            if (i == 3 || i == 4 || i == 5 || i == 6) // Columns 4, 5, 6, 7 are Latitude sub-columns (Decimal, Deg, Min, Sec)
                            {
                                headerValue = $"Latitude_{GetSubHeaderName(i - 3)}";
                            }
                            else if (i == 7 || i == 8 || i == 9 || i == 10) // Columns 8, 9, 10, 11 are Longitude sub-columns (Decimal, Deg, Min, Sec)
                            {
                                headerValue = $"Longitude_{GetSubHeaderName(i - 7)}";
                            }
                            else if (i == 27) // Column 28 might be related to Antenna Efficiency
                            {
                                headerValue = "Antenna Efficiency Receive";
                            }
                            else
                            {
                                headerValue = $"Column{i + 1}";
                            }
                        }
                        else
                        {
                            // Log what we found in cells that might be Sec columns
                            if (i == 6 || i == 10) // Columns 7 and 11 (potential Sec columns)
                            {
                                _logger.LogInformation("Column {ColumnIndex} has value: '{HeaderValue}'", i, headerValue);
                            }
                        }
                        
                        column.ColumnName = headerValue;
                        dataTable.Columns.Add(column);
                    }

                    // Read data rows starting from row 2 (skip header row)
                    for (int i = 1; i <= cells.MaxDataRow; i++)
                    {
                        // Skip empty rows
                        bool hasData = false;
                        for (int j = 0; j < cells.MaxDataColumn + 1; j++)
                        {
                            if (!string.IsNullOrWhiteSpace(cells[i, j].Value?.ToString()))
                            {
                                hasData = true;
                                break;
                            }
                        }
                        
                        if (hasData)
                        {
                            System.Data.DataRow dataRow = dataTable.NewRow();
                            for (int j = 0; j < cells.MaxDataColumn + 1; j++)
                            {
                                dataRow[j] = cells[i, j].Value?.ToString() ?? string.Empty;
                            }
                            dataTable.Rows.Add(dataRow);
                        }
                    }

                    _logger.LogInformation("Successfully read {RowCount} rows from Excel file", dataTable.Rows.Count);
                    return dataTable;
                }
                catch (Exception ex)
                {
                    _logger.LogError(ex, "Error reading Excel file: {FilePath}", filePath);
                    throw;
                }
            });
        }

        public async Task<DataTable> ReadExcelFileWithOptionsAsync(ExcelReadRequest request)
        {
            return await Task.Run(() =>
            {
                try
                {
                    _logger.LogInformation("Reading Excel file with options: {FilePath}", request.FilePath);

                    Workbook workbook = new Workbook(request.FilePath);
                    Worksheet worksheet = workbook.Worksheets[request.SheetIndex];
                    Cells cells = worksheet.Cells;

                    DataTable dataTable = new DataTable();

                    int startRow = request.HasHeader ? request.StartRow + 1 : request.StartRow;
                    int endRow = request.MaxRows > 0 ? Math.Min(startRow + request.MaxRows - 1, cells.MaxDataRow) : cells.MaxDataRow;

                    // Add columns
                    for (int i = 0; i <= cells.MaxDataColumn; i++)
                    {
                        var columnName = request.HasHeader ? cells[request.StartRow, i].Value?.ToString() ?? $"Column{i + 1}" : $"Column{i + 1}";
                        dataTable.Columns.Add(new System.Data.DataColumn(columnName, typeof(string)));
                    }

                    // Add rows
                    for (int i = startRow; i <= endRow; i++)
                    {
                        DataRow dataRow = dataTable.NewRow();
                        for (int j = 0; j <= cells.MaxDataColumn; j++)
                        {
                            dataRow[j] = cells[i, j].Value?.ToString() ?? string.Empty;
                        }
                        dataTable.Rows.Add(dataRow);
                    }

                    _logger.LogInformation("Successfully read {RowCount} rows with custom options", dataTable.Rows.Count);
                    return dataTable;
                }
                catch (Exception ex)
                {
                    _logger.LogError(ex, "Error reading Excel file with options: {FilePath}", request.FilePath);
                    throw;
                }
            });
        }

        public async Task<List<string>> GetSheetNamesAsync(string filePath)
        {
            return await Task.Run(() =>
            {
                try
                {
                    Workbook workbook = new Workbook(filePath);
                    var sheetNames = new List<string>();
                    
                    for (int i = 0; i < workbook.Worksheets.Count; i++)
                    {
                        sheetNames.Add(workbook.Worksheets[i].Name);
                    }

                    _logger.LogInformation("Found {SheetCount} sheets in Excel file: {FilePath}", sheetNames.Count, filePath);
                    return sheetNames;
                }
                catch (Exception ex)
                {
                    _logger.LogError(ex, "Error getting sheet names from: {FilePath}", filePath);
                    throw;
                }
            });
        }

        public async Task<ExcelFileInfo> GetFileInfoAsync(string filePath)
        {
            return await Task.Run(() =>
            {
                try
                {
                    var fileInfo = new FileInfo(filePath);
                    Workbook workbook = new Workbook(filePath);
                    Worksheet worksheet = workbook.Worksheets[0];
                    Cells cells = worksheet.Cells;

                    var excelFileInfo = new ExcelFileInfo
                    {
                        FileName = fileInfo.Name,
                        FilePath = filePath,
                        FileSize = fileInfo.Length,
                        LastModified = fileInfo.LastWriteTime,
                        TotalRows = cells.MaxDataRow + 1,
                        TotalColumns = cells.MaxDataColumn + 1,
                        ColumnHeaders = new List<string>()
                    };

                    // Get column headers from first row with improved logic
                    for (int i = 0; i <= cells.MaxDataColumn; i++)
                    {
                        var headerValue = cells[0, i].Value?.ToString();
                        
                        // If header is empty or null, try to infer from context or use descriptive name
                        if (string.IsNullOrWhiteSpace(headerValue))
                        {
                            // Try to infer header from context or use descriptive name
                            if (i == 3 || i == 4 || i == 5 || i == 6) // Columns 4, 5, 6, 7 are Latitude sub-columns (Decimal, Deg, Min, Sec)
                            {
                                headerValue = $"Latitude_{GetSubHeaderName(i - 3)}";
                            }
                            else if (i == 7 || i == 8 || i == 9 || i == 10) // Columns 8, 9, 10, 11 are Longitude sub-columns (Decimal, Deg, Min, Sec)
                            {
                                headerValue = $"Longitude_{GetSubHeaderName(i - 7)}";
                            }
                            else if (i == 27) // Column 28 might be related to Antenna Efficiency
                            {
                                headerValue = "Antenna Efficiency Receive";
                            }
                            else
                            {
                                headerValue = $"Column{i + 1}";
                            }
                        }
                        else
                        {
                            // Log what we found in cells that might be Sec columns
                            if (i == 6 || i == 10) // Columns 7 and 11 (potential Sec columns)
                            {
                                _logger.LogInformation("Column {ColumnIndex} has value: '{HeaderValue}'", i, headerValue);
                            }
                        }
                        
                        excelFileInfo.ColumnHeaders.Add(headerValue);
                    }

                    _logger.LogInformation("Retrieved file info for: {FileName}", fileInfo.Name);
                    return excelFileInfo;
                }
                catch (Exception ex)
                {
                    _logger.LogError(ex, "Error getting file info for: {FilePath}", filePath);
                    throw;
                }
            });
        }

        public async Task<bool> ValidateExcelFileAsync(string filePath)
        {
            return await Task.Run(() =>
            {
                try
                {
                    if (!File.Exists(filePath))
                    {
                        _logger.LogWarning("File does not exist: {FilePath}", filePath);
                        return false;
                    }

                    var extension = Path.GetExtension(filePath).ToLower();
                    if (extension != ".xlsx" && extension != ".xls")
                    {
                        _logger.LogWarning("Invalid file extension: {Extension}", extension);
                        return false;
                    }

                    // Try to load the workbook to validate it's a valid Excel file
                    using (var workbook = new Workbook(filePath))
                    {
                        if (workbook.Worksheets.Count == 0)
                        {
                            _logger.LogWarning("Excel file has no worksheets: {FilePath}", filePath);
                            return false;
                        }
                    }

                    _logger.LogInformation("Excel file validation successful: {FilePath}", filePath);
                    return true;
                }
                catch (Exception ex)
                {
                    _logger.LogError(ex, "Error validating Excel file: {FilePath}", filePath);
                    return false;
                }
            });
        }

        public async Task<DataTable> ReadSpecificRangeAsync(string filePath, int sheetIndex, int startRow, int endRow, int startCol, int endCol)
        {
            return await Task.Run(() =>
            {
                try
                {
                    _logger.LogInformation("Reading specific range from Excel file: {FilePath}", filePath);

                    Workbook workbook = new Workbook(filePath);
                    Worksheet worksheet = workbook.Worksheets[sheetIndex];
                    Cells cells = worksheet.Cells;

                    DataTable dataTable = new DataTable();

                    // Add columns
                    for (int j = startCol; j <= endCol; j++)
                    {
                        var columnName = cells[startRow, j].Value?.ToString() ?? $"Column{j + 1}";
                        dataTable.Columns.Add(new System.Data.DataColumn(columnName, typeof(string)));
                    }

                    // Add rows
                    for (int i = startRow + 1; i <= endRow; i++)
                    {
                        DataRow dataRow = dataTable.NewRow();
                        for (int j = startCol; j <= endCol; j++)
                        {
                            dataRow[j - startCol] = cells[i, j].Value?.ToString() ?? string.Empty;
                        }
                        dataTable.Rows.Add(dataRow);
                    }

                    _logger.LogInformation("Successfully read range: {RowCount} rows, {ColCount} columns", dataTable.Rows.Count, dataTable.Columns.Count);
                    return dataTable;
                }
                catch (Exception ex)
                {
                    _logger.LogError(ex, "Error reading specific range from Excel file: {FilePath}", filePath);
                    throw;
                }
            });
        }

        // Helper method to get sub-header names for Latitude/Longitude columns
        // This method provides descriptive names for sub-columns in complex headers
        private string GetSubHeaderName(int index)
        {
            return index switch
            {
                0 => "Decimal",
                1 => "Deg",
                2 => "Min",
                3 => "Sec",
                _ => $"Sub{index + 1}"
            };
        }
    }
} 