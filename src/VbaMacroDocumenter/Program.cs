using System.CommandLine;
using VbaMacroDocumenter;

var inputOption = new Option<FileInfo[]>(
    name: "--input",
    description: "Path to Excel file(s) with macros (.xlsm, .xlsb, .xls)");
inputOption.AddAlias("-i");
inputOption.IsRequired = true;
inputOption.AllowMultipleArgumentsPerToken = true;

var outputOption = new Option<DirectoryInfo?>(
    name: "--output",
    description: "Output directory for generated documentation (defaults to current directory)");
outputOption.AddAlias("-o");

var tokenOption = new Option<string?>(
    name: "--token",
    description: "GitHub token for Copilot API (or set GITHUB_TOKEN environment variable)");
tokenOption.AddAlias("-t");

var modelOption = new Option<string>(
    name: "--model",
    getDefaultValue: () => "gpt-4o",
    description: "AI model to use for documentation generation");
modelOption.AddAlias("-m");

var extractOnlyOption = new Option<bool>(
    name: "--extract-only",
    getDefaultValue: () => false,
    description: "Only extract VBA code without generating AI documentation");
extractOnlyOption.AddAlias("-e");

var verboseOption = new Option<bool>(
    name: "--verbose",
    getDefaultValue: () => false,
    description: "Show detailed output");
verboseOption.AddAlias("-v");

var rootCommand = new RootCommand("VBA Macro Documenter - Generate user-friendly documentation for Excel VBA macros using AI");
rootCommand.AddOption(inputOption);
rootCommand.AddOption(outputOption);
rootCommand.AddOption(tokenOption);
rootCommand.AddOption(modelOption);
rootCommand.AddOption(extractOnlyOption);
rootCommand.AddOption(verboseOption);

rootCommand.SetHandler(async (FileInfo[] inputFiles, DirectoryInfo? outputDir, string? token, string model, bool extractOnly, bool verbose) =>
{
    outputDir ??= new DirectoryInfo(Directory.GetCurrentDirectory());
    token ??= Environment.GetEnvironmentVariable("GITHUB_TOKEN");
    var cancellationToken = CancellationToken.None;

    // Validate inputs
    foreach (var file in inputFiles)
    {
        if (!file.Exists)
        {
            Console.Error.WriteLine($"Error: File not found: {file.FullName}");
            Environment.ExitCode = 1;
            return;
        }

        var ext = file.Extension.ToLowerInvariant();
        if (ext is not ".xlsm" and not ".xlsb" and not ".xls")
        {
            Console.Error.WriteLine($"Error: Unsupported file type: {ext}. Use .xlsm, .xlsb, or .xls files.");
            Environment.ExitCode = 1;
            return;
        }
    }

    if (!extractOnly && string.IsNullOrEmpty(token))
    {
        Console.Error.WriteLine("Error: GitHub token is required for AI documentation generation.");
        Console.Error.WriteLine("Provide it via --token option or GITHUB_TOKEN environment variable.");
        Console.Error.WriteLine("Use --extract-only to skip AI documentation and only extract VBA code.");
        Environment.ExitCode = 1;
        return;
    }

    // Ensure output directory exists
    if (!outputDir.Exists)
    {
        outputDir.Create();
    }

    var extractor = new VbaExtractor();
    DocumentationGenerator? generator = extractOnly ? null : new DocumentationGenerator(token!, model);

    foreach (var inputFile in inputFiles)
    {
        if (verbose)
        {
            Console.WriteLine($"\nProcessing: {inputFile.Name}");
        }

        try
        {
            // Extract VBA code
            var modules = extractor.ExtractVbaCode(inputFile.FullName);

            if (modules.Count == 0)
            {
                Console.WriteLine($"  No VBA modules found in {inputFile.Name}");
                continue;
            }

            if (verbose)
            {
                Console.WriteLine($"  Found {modules.Count} module(s):");
                foreach (var m in modules)
                {
                    Console.WriteLine($"    - {m.Name} ({m.Type})");
                }
            }

            // Generate output
            var baseName = Path.GetFileNameWithoutExtension(inputFile.Name);

            if (extractOnly)
            {
                // Just save the extracted VBA code
                var codeOutputPath = Path.Combine(outputDir.FullName, $"{baseName}_vba_code.md");
                await SaveExtractedCodeAsync(modules, inputFile.Name, codeOutputPath);
                Console.WriteLine($"  VBA code extracted to: {codeOutputPath}");
            }
            else
            {
                // Generate AI documentation
                Console.WriteLine($"  Generating documentation for {inputFile.Name}...");
                
                var documentation = await generator!.GenerateDocumentationAsync(
                    modules, 
                    inputFile.Name, 
                    cancellationToken);

                var docOutputPath = Path.Combine(outputDir.FullName, $"{baseName}_documentation.md");
                await File.WriteAllTextAsync(docOutputPath, documentation, cancellationToken);
                Console.WriteLine($"  Documentation saved to: {docOutputPath}");
            }
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"  Error processing {inputFile.Name}: {ex.Message}");
            if (verbose)
            {
                Console.Error.WriteLine(ex.StackTrace);
            }
            Environment.ExitCode = 1;
        }
    }
}, inputOption, outputOption, tokenOption, modelOption, extractOnlyOption, verboseOption);

return await rootCommand.InvokeAsync(args);

static async Task SaveExtractedCodeAsync(List<VbaExtractor.VbaModule> modules, string fileName, string outputPath)
{
    var content = new System.Text.StringBuilder();
    
    content.AppendLine($"# VBA Code from {fileName}");
    content.AppendLine();
    content.AppendLine($"> Extracted: {DateTime.Now:yyyy-MM-dd HH:mm}");
    content.AppendLine();

    foreach (var module in modules)
    {
        content.AppendLine($"## {module.Name} ({module.Type})");
        content.AppendLine();
        content.AppendLine("```vba");
        content.AppendLine(module.Code);
        content.AppendLine("```");
        content.AppendLine();
    }

    await File.WriteAllTextAsync(outputPath, content.ToString());
}

