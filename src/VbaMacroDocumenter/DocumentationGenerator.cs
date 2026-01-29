using Azure;
using Azure.AI.Inference;

namespace VbaMacroDocumenter;

/// <summary>
/// Generates user-friendly markdown documentation for VBA code using GitHub Copilot
/// </summary>
public class DocumentationGenerator
{
    private readonly ChatCompletionsClient _client;
    private readonly string _modelName;

    /// <summary>
    /// Creates a new documentation generator using GitHub Models API
    /// </summary>
    /// <param name="githubToken">GitHub Personal Access Token with copilot scope</param>
    /// <param name="modelName">Model name to use (default: gpt-4o)</param>
    public DocumentationGenerator(string githubToken, string modelName = "gpt-4o")
    {
        _modelName = modelName;
        _client = new ChatCompletionsClient(
            new Uri("https://models.inference.ai.azure.com"),
            new AzureKeyCredential(githubToken)
        );
    }

    /// <summary>
    /// Generates markdown documentation for VBA modules
    /// </summary>
    /// <param name="modules">Collection of VBA modules to document</param>
    /// <param name="fileName">Name of the source Excel file</param>
    /// <returns>Markdown documentation string</returns>
    public async Task<string> GenerateDocumentationAsync(
        IEnumerable<VbaExtractor.VbaModule> modules, 
        string fileName,
        CancellationToken cancellationToken = default)
    {
        var moduleList = modules.ToList();
        
        if (moduleList.Count == 0)
        {
            return GenerateEmptyDocumentation(fileName);
        }

        var documentation = new System.Text.StringBuilder();
        
        // Generate header
        documentation.AppendLine($"# {Path.GetFileNameWithoutExtension(fileName)} - Macro Documentation");
        documentation.AppendLine();
        documentation.AppendLine($"> Auto-generated documentation for Excel macros");
        documentation.AppendLine($"> Source file: `{fileName}`");
        documentation.AppendLine($"> Generated: {DateTime.Now:yyyy-MM-dd HH:mm}");
        documentation.AppendLine();

        // Generate overview
        var overview = await GenerateOverviewAsync(moduleList, cancellationToken);
        documentation.AppendLine("## Overview");
        documentation.AppendLine();
        documentation.AppendLine(overview);
        documentation.AppendLine();

        // Generate table of contents
        documentation.AppendLine("## Contents");
        documentation.AppendLine();
        foreach (var module in moduleList)
        {
            var anchor = module.Name.ToLowerInvariant().Replace(" ", "-");
            documentation.AppendLine($"- [{module.Name}](#{anchor}) ({module.Type})");
        }
        documentation.AppendLine();

        // Generate documentation for each module
        documentation.AppendLine("## Modules");
        documentation.AppendLine();

        foreach (var module in moduleList)
        {
            var moduleDoc = await GenerateModuleDocumentationAsync(module, cancellationToken);
            documentation.AppendLine(moduleDoc);
            documentation.AppendLine();
        }

        return documentation.ToString();
    }

    /// <summary>
    /// Generates an overview of all macros in the file
    /// </summary>
    private async Task<string> GenerateOverviewAsync(
        List<VbaExtractor.VbaModule> modules, 
        CancellationToken cancellationToken)
    {
        var allCode = string.Join("\n\n---\n\n", modules.Select(m => $"' Module: {m.Name}\n{m.Code}"));
        
        var systemPrompt = """
            You are a technical writer creating documentation for non-technical users.
            Your task is to provide a brief, high-level overview of what an Excel macro file does.
            
            Guidelines:
            - Write in simple, clear language that non-technical users can understand
            - Focus on the practical benefits and functionality
            - Avoid technical jargon
            - Keep the overview to 2-3 paragraphs maximum
            - Highlight the main features and capabilities
            """;

        var userPrompt = $"""
            Please provide a brief overview of what this Excel macro file does. 
            The file contains {modules.Count} module(s).
            
            Here is the VBA code:
            
            ```vba
            {TruncateCode(allCode, 8000)}
            ```
            
            Write a non-technical overview explaining what functionality this macro provides to users.
            """;

        return await CallCopilotAsync(systemPrompt, userPrompt, cancellationToken);
    }

    /// <summary>
    /// Generates documentation for a single VBA module
    /// </summary>
    private async Task<string> GenerateModuleDocumentationAsync(
        VbaExtractor.VbaModule module, 
        CancellationToken cancellationToken)
    {
        var systemPrompt = """
            You are a technical writer creating documentation for non-technical users.
            Your task is to document a VBA module from an Excel macro.
            
            Guidelines:
            - Write in simple, clear language that non-technical users can understand
            - Explain what each main subroutine/function does in practical terms
            - Describe the user experience - what will happen when the macro runs
            - Mention any user inputs required (like clicking buttons, filling cells)
            - Note any important things users should know before running the macro
            - Use markdown formatting
            - Include a "How to Use" section with step-by-step instructions if applicable
            - Avoid technical VBA/programming terminology where possible
            """;

        var userPrompt = $"""
            Please document the following VBA module named "{module.Name}" (Type: {module.Type}).
            
            ```vba
            {TruncateCode(module.Code, 6000)}
            ```
            
            Create user-friendly documentation that explains:
            1. What this module does
            2. What features/functions it provides
            3. How a user would use it
            4. Any important notes or warnings
            
            Format your response as markdown, starting with a level 3 heading (###) for the module name.
            """;

        return await CallCopilotAsync(systemPrompt, userPrompt, cancellationToken);
    }

    /// <summary>
    /// Calls the GitHub Copilot API
    /// </summary>
    private async Task<string> CallCopilotAsync(
        string systemPrompt, 
        string userPrompt, 
        CancellationToken cancellationToken)
    {
        var messages = new List<ChatRequestMessage>
        {
            new ChatRequestSystemMessage(systemPrompt),
            new ChatRequestUserMessage(userPrompt)
        };

        var options = new ChatCompletionsOptions(messages)
        {
            Model = _modelName,
            Temperature = 0.3f,
            MaxTokens = 2000
        };

        try
        {
            var response = await _client.CompleteAsync(options, cancellationToken);
            return response.Value.Content ?? "Documentation could not be generated.";
        }
        catch (Exception ex)
        {
            return $"*Error generating documentation: {ex.Message}*";
        }
    }

    /// <summary>
    /// Generates documentation for files with no VBA code
    /// </summary>
    private static string GenerateEmptyDocumentation(string fileName)
    {
        return $"""
            # {Path.GetFileNameWithoutExtension(fileName)}
            
            > Source file: `{fileName}`
            > Generated: {DateTime.Now:yyyy-MM-dd HH:mm}
            
            ## No Macros Found
            
            This Excel file does not contain any VBA macros or the macro content could not be extracted.
            
            Possible reasons:
            - The file may be a standard Excel file (.xlsx) without macros
            - The macros may be protected or encrypted
            - The file format may not be supported
            """;
    }

    /// <summary>
    /// Truncates code to fit within token limits
    /// </summary>
    private static string TruncateCode(string code, int maxChars)
    {
        if (string.IsNullOrEmpty(code) || code.Length <= maxChars)
        {
            return code;
        }

        return code[..maxChars] + "\n\n' ... (code truncated for brevity)";
    }
}
