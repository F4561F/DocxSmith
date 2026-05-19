namespace DocxSmith.Desktop.Models;

public sealed class CoreMetadataSnapshot
{
    public string Title { get; init; } = string.Empty;
    public string Subject { get; init; } = string.Empty;
    public string Author { get; init; } = string.Empty;
    public string Category { get; init; } = string.Empty;
    public string Comments { get; init; } = string.Empty;
    public string ContentStatus { get; init; } = string.Empty;
    public DateTimeOffset? CreatedUtc { get; init; }
    public string Identifier { get; init; } = string.Empty;
    public string Keywords { get; init; } = string.Empty;
    public string Language { get; init; } = string.Empty;
    public string LastModifiedBy { get; init; } = string.Empty;
    public DateTimeOffset? LastPrintedUtc { get; init; }
    public DateTimeOffset? ModifiedUtc { get; init; }
    public string Revision { get; init; } = string.Empty;
    public string Version { get; init; } = string.Empty;
}
