using AccessToExcel.Models;
using System.IO;
using System.Text.Json;

namespace AccessToExcel.Services
{
    public class MappingService
    {
        public void SaveMapping(string filePath, MappingDefinition mapping)
        {
            var opts = new JsonSerializerOptions { WriteIndented = true };
            var json = JsonSerializer.Serialize(mapping, opts);
            File.WriteAllText(filePath, json);
        }

        public MappingDefinition LoadMapping(string filePath)
        {
            var json = File.ReadAllText(filePath);
            var mapping = JsonSerializer.Deserialize<MappingDefinition>(json);
            return mapping ?? new MappingDefinition();
        }
    }
}