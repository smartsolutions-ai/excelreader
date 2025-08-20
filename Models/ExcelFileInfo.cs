using Newtonsoft.Json;

namespace excelreader.Models
{
    public class ExcelFileInfo
    {
        [JsonProperty("fileName")]
        public string FileName { get; set; } = string.Empty;
        
        [JsonProperty("filePath")]
        public string FilePath { get; set; } = string.Empty;
        
        [JsonProperty("fileSize")]
        public long FileSize { get; set; }
        
        [JsonProperty("lastModified")]
        public DateTime LastModified { get; set; }
        
        [JsonProperty("totalRows")]
        public int TotalRows { get; set; }
        
        [JsonProperty("totalColumns")]
        public int TotalColumns { get; set; }
        
        [JsonProperty("columnHeaders")]
        public List<string> ColumnHeaders { get; set; } = new List<string>();
    }
} 