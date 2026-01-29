# VBA Macro Documenter

A .NET CLI tool that extracts VBA code from Excel macro files (`.xlsm`, `.xlsb`, `.xls`) and generates user-friendly markdown documentation using GitHub Copilot AI.

## Features

- 🔍 **Extract VBA Code** - Extracts all VBA modules (worksheets, modules, forms) from Excel macro files
- 📝 **AI-Powered Documentation** - Generates non-technical documentation using GitHub Models (Copilot)
- 🎯 **Smart Module Detection** - Automatically identifies worksheets, workbooks, and standard modules
- 📊 **Markdown Output** - Clean, formatted markdown documentation
- 🚀 **CLI Interface** - Easy-to-use command-line interface

## Requirements

- .NET 10.0 SDK or later
- GitHub Personal Access Token (for AI documentation generation)
  - Models scope: `read:packages` or use GitHub Copilot access

## Installation

### Build from Source

```bash
cd src/VbaMacroDocumenter
dotnet build
```

### Run Directly

```bash
dotnet run -- [options]
```

## Usage

### Extract VBA Code Only

```bash
dotnet run -- -i path/to/file.xlsm -e -o output/
```

### Extract and Generate AI Documentation

```bash
dotnet run -- -i path/to/file.xlsm -o output/ --token $GITHUB_TOKEN
```

### Full Example with Custom Model

```bash
dotnet run -- \
  --input MyMacro.xlsm \
  --output ./docs \
  --token ghp_your_token_here \
  --model gpt-4o \
  --verbose
```

## Command-Line Options

| Option | Short | Description | Default |
|--------|-------|-------------|---------|
| `--input` | `-i` | Path to Excel file (.xlsm, .xlsb, .xls) | **Required** |
| `--output` | `-o` | Output directory for markdown files | Current directory |
| `--token` | `-t` | GitHub personal access token | Environment `GITHUB_TOKEN` |
| `--model` | `-m` | AI model to use | `gpt-4o` |
| `--extract-only` | `-e` | Extract VBA without AI documentation | `false` |
| `--verbose` | `-v` | Enable verbose output | `false` |

## How It Works

1. **VBA Extraction** (`VbaExtractor.cs`)
   - Opens Excel file as OLE compound document
   - Locates `vbaProject.bin` stream
   - Parses VBA project structure (dir stream)
   - Decompresses VBA code using MS-OVBA compression algorithm
   - Outputs raw VBA code to markdown

2. **AI Documentation** (`DocumentationGenerator.cs`)
   - Sends extracted VBA code to GitHub Models API
   - Uses system prompt to guide AI for non-technical audience
   - Generates comprehensive documentation with:
     - Overview of functionality
     - Key features
     - Step-by-step workflow
     - Usage instructions
     - Prerequisites

## Output Format

### VBA Code Output (`*_vba_code.md`)

```markdown
# VBA Code from filename.xlsm

> Extracted: 2026-01-29

## ModuleName (Module Type)

```vba
Sub ExampleMacro()
    ' VBA code here
End Sub
```
```

### AI Documentation (`*_documentation.md`)

Generated markdown with sections tailored for non-technical users.

## Dependencies

- **OpenMcdf** (2.4.1) - OLE compound file parsing
- **Kavod.Vba.Compression** (0.0.2-alpha) - VBA decompression
- **System.CommandLine** (2.0.0-beta4) - CLI argument parsing
- **Azure.AI.Inference** (1.0.0-beta.5) - GitHub Models API
- **Microsoft.Extensions.AI** (10.2.0) - AI abstractions

## Environment Variables

| Variable | Purpose |
|----------|---------|
| `GITHUB_TOKEN` | GitHub personal access token for AI features |

## Examples

### Process Single File

```bash
# Extract only
dotnet run -- -i ~/Documents/Report.xlsm -e -o ~/Desktop/docs

# With AI documentation
dotnet run -- -i ~/Documents/Report.xlsm -o ~/Desktop/docs --token $GITHUB_TOKEN
```

### Batch Processing

```bash
for file in *.xlsm; do
  dotnet run -- -i "$file" -o ./output --token $GITHUB_TOKEN
done
```

## Troubleshooting

### "Could not find vbaProject.bin"

The Excel file doesn't contain macros or is not a macro-enabled format.

### "GitHub token not provided"

Set the `GITHUB_TOKEN` environment variable or use `--token` option.

### "Failed to decompress VBA code"

The VBA project may use an unsupported compression format or be corrupted.

## License

MIT License - Free to use, modify, and distribute with attribution.

## Contributing

Contributions welcome! Please feel free to submit issues and pull requests.

## Author

Created with GitHub Copilot

## Acknowledgments

- [OpenMcdf](https://github.com/ironfede/openmcdf) - OLE compound file library
- [Kavod.Vba.Compression](https://github.com/rossknudsen/Kavod.Vba.Compression) - VBA decompression
- [GitHub Models](https://github.com/marketplace/models) - AI-powered documentation
