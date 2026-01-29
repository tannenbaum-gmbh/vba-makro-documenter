using System.IO.Compression;
using System.Text;
using Kavod.Vba.Compression;
using OpenMcdf;

namespace VbaMacroDocumenter;

/// <summary>
/// Extracts VBA code from Excel macro-enabled files (.xlsm, .xlsb, .xls)
/// </summary>
public class VbaExtractor
{
    /// <summary>
    /// Represents a VBA module extracted from an Excel file
    /// </summary>
    public record VbaModule(string Name, string Code, string Type);

    /// <summary>
    /// Extracts all VBA modules from an Excel file
    /// </summary>
    public List<VbaModule> ExtractVbaCode(string filePath)
    {
        var extension = Path.GetExtension(filePath).ToLowerInvariant();
        
        return extension switch
        {
            ".xlsm" or ".xlsb" => ExtractFromXlsx(filePath),
            ".xls" => ExtractFromXls(filePath),
            _ => throw new NotSupportedException($"File extension '{extension}' is not supported. Use .xlsm, .xlsb, or .xls files.")
        };
    }

    /// <summary>
    /// Extracts VBA from Office Open XML format (.xlsm, .xlsb)
    /// </summary>
    private List<VbaModule> ExtractFromXlsx(string filePath)
    {
        var modules = new List<VbaModule>();
        
        using var archive = ZipFile.OpenRead(filePath);
        var vbaProjectEntry = archive.GetEntry("xl/vbaProject.bin");
        
        if (vbaProjectEntry == null)
        {
            return modules;
        }

        using var stream = vbaProjectEntry.Open();
        using var memoryStream = new MemoryStream();
        stream.CopyTo(memoryStream);
        memoryStream.Position = 0;

        modules.AddRange(ExtractFromVbaProject(memoryStream));
        return modules;
    }

    /// <summary>
    /// Extracts VBA from legacy Excel format (.xls)
    /// </summary>
    private List<VbaModule> ExtractFromXls(string filePath)
    {
        var modules = new List<VbaModule>();
        
        using var fileStream = File.OpenRead(filePath);
        using var cf = new CompoundFile(fileStream);
        
        var vbaStorage = FindVbaStorage(cf.RootStorage);
        if (vbaStorage == null)
        {
            return modules;
        }

        modules.AddRange(ExtractModulesFromStorage(vbaStorage));
        return modules;
    }

    /// <summary>
    /// Extracts VBA modules from a vbaProject.bin stream
    /// </summary>
    private List<VbaModule> ExtractFromVbaProject(Stream vbaProjectStream)
    {
        var modules = new List<VbaModule>();
        
        using var cf = new CompoundFile(vbaProjectStream);
        var vbaStorage = FindVbaStorage(cf.RootStorage);
        
        if (vbaStorage == null)
        {
            return modules;
        }

        modules.AddRange(ExtractModulesFromStorage(vbaStorage));
        return modules;
    }

    /// <summary>
    /// Finds the VBA storage within a compound file
    /// </summary>
    private CFStorage? FindVbaStorage(CFStorage root)
    {
        try
        {
            return root.GetStorage("VBA");
        }
        catch
        {
            return SearchForVbaStorage(root);
        }
    }

    private CFStorage? SearchForVbaStorage(CFStorage storage)
    {
        CFStorage? result = null;
        
        storage.VisitEntries(entry =>
        {
            if (result != null) return;
            
            if (entry is CFStorage subStorage)
            {
                if (entry.Name.Equals("VBA", StringComparison.OrdinalIgnoreCase))
                {
                    result = subStorage;
                }
                else
                {
                    result = SearchForVbaStorage(subStorage);
                }
            }
        }, false);
        
        return result;
    }

    /// <summary>
    /// Extracts modules from the VBA storage
    /// </summary>
    private List<VbaModule> ExtractModulesFromStorage(CFStorage vbaStorage)
    {
        var modules = new List<VbaModule>();
        
        // Parse the dir stream to get module information including offsets
        var moduleInfos = ParseDirStream(vbaStorage);
        
        foreach (var info in moduleInfos)
        {
            try
            {
                var stream = vbaStorage.GetStream(info.StreamName);
                var code = ExtractModuleCode(stream, info.TextOffset);
                
                if (!string.IsNullOrWhiteSpace(code))
                {
                    modules.Add(new VbaModule(info.Name, code, info.Type));
                }
            }
            catch
            {
                // Stream not found or error reading
            }
        }
        
        // Fallback: if no modules found via dir parsing, try all streams directly
        if (modules.Count == 0)
        {
            vbaStorage.VisitEntries(entry =>
            {
                if (entry is CFStream stream && !IsSystemStream(entry.Name))
                {
                    var code = ExtractModuleCode(stream, 0);
                    if (!string.IsNullOrWhiteSpace(code))
                    {
                        var moduleType = DetermineModuleType(entry.Name, "Module");
                        modules.Add(new VbaModule(entry.Name, code, moduleType));
                    }
                }
            }, false);
        }
        
        return modules;
    }

    private record ModuleInfo(string Name, string StreamName, string Type, int TextOffset);

    /// <summary>
    /// Parses the dir stream to extract module information
    /// </summary>
    private List<ModuleInfo> ParseDirStream(CFStorage vbaStorage)
    {
        var modules = new List<ModuleInfo>();
        
        try
        {
            var dirStream = vbaStorage.GetStream("dir");
            var compressedData = dirStream.GetData();
            var dirData = VbaCompression.Decompress(compressedData);
            
            int offset = 0;
            string? currentModuleName = null;
            string? currentStreamName = null;
            string currentType = "Module";
            int textOffset = 0;
            
            while (offset < dirData.Length - 6)
            {
                var recordId = BitConverter.ToUInt16(dirData, offset);
                var recordSize = BitConverter.ToInt32(dirData, offset + 2);
                
                offset += 6;
                
                if (recordSize < 0 || offset + recordSize > dirData.Length)
                    break;
                
                switch (recordId)
                {
                    case 0x0019: // MODULENAME
                        currentModuleName = Encoding.ASCII.GetString(dirData, offset, recordSize).TrimEnd('\0');
                        break;
                    case 0x0047: // MODULEUNICODENAME
                        // Use unicode name if available
                        var unicodeName = Encoding.Unicode.GetString(dirData, offset, recordSize).TrimEnd('\0');
                        if (!string.IsNullOrEmpty(unicodeName))
                            currentModuleName = unicodeName;
                        break;
                    case 0x001A: // MODULESTREAMNAME
                        currentStreamName = Encoding.ASCII.GetString(dirData, offset, recordSize).TrimEnd('\0');
                        break;
                    case 0x0031: // MODULEOFFSET
                        if (recordSize >= 4)
                            textOffset = BitConverter.ToInt32(dirData, offset);
                        break;
                    case 0x0021: // MODULETYPE - Procedural
                        currentType = "Module";
                        break;
                    case 0x0022: // MODULETYPE - Document/Class
                        currentType = "Class";
                        break;
                    case 0x002B: // TERMINATOR for module
                        if (currentModuleName != null)
                        {
                            var streamName = currentStreamName ?? currentModuleName;
                            var moduleType = DetermineModuleType(currentModuleName, currentType);
                            modules.Add(new ModuleInfo(currentModuleName, streamName, moduleType, textOffset));
                        }
                        currentModuleName = null;
                        currentStreamName = null;
                        textOffset = 0;
                        currentType = "Module";
                        break;
                }
                
                offset += recordSize;
            }
        }
        catch
        {
            // If dir parsing fails, fall back to scanning streams
            vbaStorage.VisitEntries(entry =>
            {
                if (entry is CFStream && !IsSystemStream(entry.Name))
                {
                    modules.Add(new ModuleInfo(entry.Name, entry.Name, "Module", 0));
                }
            }, false);
        }
        
        return modules;
    }

    private string DetermineModuleType(string moduleName, string baseType)
    {
        var nameLower = moduleName.ToLowerInvariant();
        
        if (nameLower.StartsWith("sheet") || nameLower.Contains("worksheet") || 
            nameLower.StartsWith("sayfa") || nameLower.Contains("çalışma"))
            return "Worksheet";
        if (nameLower == "thisworkbook" || nameLower.Contains("workbook") || 
            nameLower.Contains("buçalışma") || nameLower.StartsWith("buçalışmakitabı"))
            return "Workbook";
        if (nameLower.StartsWith("userform") || nameLower.StartsWith("frm"))
            return "UserForm";
        if (baseType == "Class" || nameLower.StartsWith("class") || nameLower.StartsWith("cls"))
            return "Class";
        
        return "Module";
    }

    private bool IsSystemStream(string name)
    {
        var systemStreams = new[] { "dir", "_VBA_PROJECT", "__SRP_", "PROJECT", "PROJECTwm", "PROJECTlk" };
        return systemStreams.Any(s => name.StartsWith(s, StringComparison.OrdinalIgnoreCase));
    }

    /// <summary>
    /// Extracts VBA code from a module stream using Kavod.Vba.Compression
    /// </summary>
    private string ExtractModuleCode(CFStream stream, int textOffset)
    {
        var data = stream.GetData();
        if (data == null || data.Length == 0)
            return string.Empty;

        // Try multiple approaches
        string? code = null;
        
        // Approach 1: Use textOffset if provided
        if (textOffset > 0 && textOffset < data.Length)
        {
            code = TryDecompress(data, textOffset);
            if (code != null)
            {
                return code;
            }
        }
        
        // Approach 2: Search for compression signature (0x01) in the data
        // Search the entire stream since the offset can be large
        for (int i = 0; i < data.Length - 3; i++)
        {
            if (data[i] == 0x01 && i + 3 < data.Length)
            {
                // Check if the next bytes look like a valid chunk header
                // Chunk header should have signature bits 0b011 in upper nibble
                var header = BitConverter.ToUInt16(data, i + 1);
                var signature = (header >> 12) & 0x07;
                if (signature == 0x03 || signature == 0x07) // compressed or uncompressed chunk
                {
                    code = TryDecompress(data, i);
                    if (code != null)
                    {
                        return code;
                    }
                }
            }
        }
        
        // Approach 3: Try from offset 0
        code = TryDecompress(data, 0);
        if (code != null)
        {
            return code;
        }
        
        return string.Empty;
    }
    
    private string? TryDecompress(byte[] data, int offset)
    {
        try
        {
            byte[] compressedSource;
            if (offset > 0)
            {
                compressedSource = new byte[data.Length - offset];
                Array.Copy(data, offset, compressedSource, 0, compressedSource.Length);
            }
            else
            {
                compressedSource = data;
            }
            
            var decompressed = VbaCompression.Decompress(compressedSource);
            var code = Encoding.UTF8.GetString(decompressed);
            var cleanedCode = CleanVbaCode(code);
            
            // Check if content is mostly printable ASCII
            var printableRatio = cleanedCode.Count(c => c >= 32 && c < 127) / (double)Math.Max(cleanedCode.Length, 1);
            
            if (cleanedCode.Length > 50 && printableRatio > 0.7 && ContainsVbaCode(cleanedCode))
            {
                return cleanedCode;
            }
        }
        catch
        {
            // Decompression failed, try next approach
        }
        
        return null;
    }
    
    /// <summary>
    /// Checks if the extracted text looks like valid VBA code
    /// </summary>
    private bool ContainsVbaCode(string code)
    {
        var keywords = new[] { 
            "Sub ", "Function ", "End Sub", "End Function", 
            "Dim ", "Private ", "Public ", "Attribute VB_",
            "Option Explicit", "Set ", "If ", "For ", "While ",
            "' ", "'=", "MsgBox", "Range(", "Cells("
        };
        return keywords.Any(kw => code.Contains(kw, StringComparison.OrdinalIgnoreCase));
    }

    /// <summary>
    /// Cleans up extracted VBA code
    /// </summary>
    private string CleanVbaCode(string code)
    {
        if (string.IsNullOrEmpty(code))
            return string.Empty;

        // Remove null and control characters except newlines and tabs
        var sb = new StringBuilder();
        foreach (var c in code)
        {
            if (c == '\r' || c == '\n' || c == '\t' || c >= 32)
            {
                sb.Append(c);
            }
        }
        
        code = sb.ToString();
        
        // Split into lines and clean up
        var lines = code.Split('\n')
            .Select(l => l.TrimEnd('\r'))
            .SkipWhile(l => string.IsNullOrWhiteSpace(l))
            .ToList();

        return string.Join(Environment.NewLine, lines).Trim();
    }
}
