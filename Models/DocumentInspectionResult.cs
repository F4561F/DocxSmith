namespace DocxSmith.Desktop.Models;

public sealed class DocumentInspectionResult
{
    public CoreMetadataSnapshot CoreMetadata { get; init; } = new();
    public int? TotalEditingTimeMinutes { get; init; }
    public FileTimeSnapshot FileTimes { get; init; } = new();
}
