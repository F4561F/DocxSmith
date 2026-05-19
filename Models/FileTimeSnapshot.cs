namespace DocxSmith.Desktop.Models;

public sealed class FileTimeSnapshot
{
    public DateTimeOffset? CreationTime { get; init; }
    public DateTimeOffset? ModifiedTime { get; init; }
    public DateTimeOffset? AccessedTime { get; init; }
    public DateTimeOffset? ChangedTime { get; init; }
}
