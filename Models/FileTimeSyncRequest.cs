namespace DocxSmith.Desktop.Models;

public sealed class FileTimeSyncRequest
{
    public string SourcePath { get; set; } = string.Empty;
    public string TargetPath { get; set; } = string.Empty;
}
