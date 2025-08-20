using Newtonsoft.Json;

namespace excelreader.Models
{
    public class ExcelReadRequest
    {
        [JsonProperty("filePath")]
        public string FilePath { get; set; } = string.Empty;
        
        [JsonProperty("sheetIndex")]
        public int SheetIndex { get; set; } = 0;
        
        [JsonProperty("hasHeader")]
        public bool HasHeader { get; set; } = true;
        
        [JsonProperty("startRow")]
        public int StartRow { get; set; } = 0;
        
        [JsonProperty("maxRows")]
        public int MaxRows { get; set; } = 0; // 0 means read all rows
    }
} 