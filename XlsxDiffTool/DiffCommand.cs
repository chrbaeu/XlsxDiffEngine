using CliFx;
using CliFx.Binding;
using CliFx.Infrastructure;
using System.IO;
using XlsxDiffTool.Models;
using XlsxDiffTool.Services;

namespace XlsxDiffTool;

[Command("diff", Description = "Compares two Excel files and saves the differences in an output file.")]
internal sealed partial class DiffCommand(
    DiffConfigModel diffConfigModel,
    DiffConfigService diffConfigService,
    ExcelDiffService excelDiffService
    ) : ICommand
{

    [CommandOption("oldPath", 'o', Description = "Path for the older source .xlsx file.")]
    public required string OldPath { get; set; } = "";

    [CommandOption("newPath", 'n', Description = "Path for the newer source .xlsx file.")]
    public required string NewPath { get; set; } = "";

    [CommandOption("configPath", 'c', Description = "Path for the configuration to be used for the diff process.")]
    public string ConfigPath { get; set; } = "";

    [CommandOption("diffResultPath", 'd', Description = "Path for the resulting diff .xlsx file.")]
    public string DiffPath { get; set; } = ".";

    public async ValueTask ExecuteAsync(IConsole console)
    {
        if (!File.Exists(OldPath))
        {
            throw new FileNotFoundException($"The file {OldPath} was not found.");
        }
        if (!File.Exists(NewPath))
        {
            throw new FileNotFoundException($"The file {NewPath} was not found.");
        }
        if (string.IsNullOrEmpty(ConfigPath))
        {
            await diffConfigService.Reset();
        }
        else
        {
            if (!File.Exists(ConfigPath))
            {
                throw new FileNotFoundException($"The file {ConfigPath} was not found.");
            }
            if (!await diffConfigService.Import(ConfigPath))
            {
                throw new InvalidDataException($"Failed to import configuration from '{ConfigPath}'.");
            }
        }
        diffConfigModel.OldFileConfig.FilePath = OldPath;
        diffConfigModel.NewFileConfig.FilePath = NewPath;
        if (!string.IsNullOrWhiteSpace(DiffPath))
        {
            diffConfigModel.OutputFileConfig.FilePath = DiffPath;
            diffConfigModel.OutputFileConfig.IsFolderConfig = !string.Equals(Path.GetExtension(DiffPath), ".xlsx", StringComparison.OrdinalIgnoreCase);
        }
        if (!excelDiffService.SaveDiff())
        {
            throw new InvalidOperationException("Saving diff file failed.");
        }
        console.Output.WriteLine("Diff file successfully saved.");
    }

}
