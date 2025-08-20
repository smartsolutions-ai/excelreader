using Newtonsoft.Json;

namespace excelreader.Models
{
    public class ExcelData
    {
        [JsonProperty("id")]
        public int Id { get; set; }
        
        [JsonProperty("column1")]
        public string? Column1 { get; set; }
        
        [JsonProperty("column2")]
        public string? Column2 { get; set; }
        
        [JsonProperty("column3")]
        public string? Column3 { get; set; }
        
        [JsonProperty("column4")]
        public string? Column4 { get; set; }
        
        [JsonProperty("column5")]
        public string? Column5 { get; set; }
        
        [JsonProperty("column6")]
        public string? Column6 { get; set; }
        
        [JsonProperty("column7")]
        public string? Column7 { get; set; }
        
        [JsonProperty("column8")]
        public string? Column8 { get; set; }
        
        [JsonProperty("column9")]
        public string? Column9 { get; set; }
        
        [JsonProperty("column10")]
        public string? Column10 { get; set; }
        
        [JsonProperty("importDate")]
        public DateTime? ImportDate { get; set; }
        
        [JsonProperty("fileName")]
        public string? FileName { get; set; }
    }
} 