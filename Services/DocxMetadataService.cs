using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using DocxSmith.Desktop.Models;

namespace DocxSmith.Desktop.Services;

public sealed class DocxMetadataService
{
    private const string CoreXmlPath = "docProps/core.xml";
    private const string AppXmlPath = "docProps/app.xml";

    private static readonly XNamespace Cp = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties";
    private static readonly XNamespace Dc = "http://purl.org/dc/elements/1.1/";
    private static readonly XNamespace Dcterms = "http://purl.org/dc/terms/";
    private static readonly XNamespace Xsi = "http://www.w3.org/2001/XMLSchema-instance";
    private static readonly XNamespace Ap = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties";

    private static readonly string[] AcceptedInputFormats =
    [
        "yyyy-MM-dd HH:mm:ss",
        "yyyy-MM-dd HH:mm",
        "yyyy-MM-dd",
        "yyyyMMddHHmmss",
        "yyyyMMdd"
    ];

    public DocumentInspectionResult ReadDocument(string docxPath)
    {
        var fullPath = RequireExistingFile(docxPath);

        return new DocumentInspectionResult
        {
            CoreMetadata = ReadCoreMetadata(fullPath),
            TotalEditingTimeMinutes = ReadTotalEditingTime(fullPath),
            FileTimes = ReadFileTimes(fullPath)
        };
    }

    public CoreMetadataSnapshot ReadCoreMetadata(string docxPath)
    {
        var fullPath = RequireExistingFile(docxPath);

        using var archive = ZipFile.OpenRead(fullPath);
        var entry = archive.GetEntry(CoreXmlPath)
            ?? throw new InvalidOperationException("DOCX 中缺少 docProps/core.xml。");

        using var stream = entry.Open();
        var document = XDocument.Load(stream, LoadOptions.PreserveWhitespace);
        var root = document.Root ?? throw new InvalidOperationException("core.xml 格式无效。");

        return new CoreMetadataSnapshot
        {
            Title = ReadText(root, Dc + "title"),
            Subject = ReadText(root, Dc + "subject"),
            Author = ReadText(root, Dc + "creator"),
            Category = ReadText(root, Cp + "category"),
            Comments = ReadText(root, Dc + "description"),
            ContentStatus = ReadText(root, Cp + "contentStatus"),
            CreatedUtc = ReadDate(root, Dcterms + "created"),
            Identifier = ReadText(root, Dc + "identifier"),
            Keywords = ReadText(root, Cp + "keywords"),
            Language = ReadText(root, Dc + "language"),
            LastModifiedBy = ReadText(root, Cp + "lastModifiedBy"),
            LastPrintedUtc = ReadDate(root, Cp + "lastPrinted"),
            ModifiedUtc = ReadDate(root, Dcterms + "modified"),
            Revision = ReadText(root, Cp + "revision"),
            Version = ReadText(root, Cp + "version")
        };
    }

    public string WriteCoreMetadata(CoreMetadataFormData form)
    {
        ArgumentNullException.ThrowIfNull(form);

        var inputPath = RequireExistingFile(form.InputPath);
        var outputPath = ResolveOutputPath(inputPath, form.OutputPath, "_updated");
        var samePath = PathsEqual(inputPath, outputPath);
        var workingOutputPath = samePath ? CreateTemporarySiblingDocxPath(inputPath) : outputPath;

        try
        {
            RewritePackage(
                inputPath,
                workingOutputPath,
                (entry, stream) =>
                {
                    if (!string.Equals(entry.FullName, CoreXmlPath, StringComparison.Ordinal))
                    {
                        return null;
                    }

                    var document = XDocument.Load(stream, LoadOptions.PreserveWhitespace);
                    var root = document.Root ?? throw new InvalidOperationException("core.xml 格式无效。");

                    ApplyTextField(root, Dc + "title", form.Title, "标题");
                    ApplyTextField(root, Dc + "subject", form.Subject, "主题");
                    ApplyTextField(root, Dc + "creator", form.Author, "作者");
                    ApplyTextField(root, Cp + "category", form.Category, "分类");
                    ApplyTextField(root, Dc + "description", form.Comments, "备注");
                    ApplyTextField(root, Cp + "contentStatus", form.ContentStatus, "内容状态");
                    ApplyDateField(root, Dcterms + "created", form.Created, "创建时间", true);
                    ApplyTextField(root, Dc + "identifier", form.Identifier, "标识符");
                    ApplyTextField(root, Cp + "keywords", form.Keywords, "关键词");
                    ApplyTextField(root, Dc + "language", form.Language, "语言");
                    ApplyTextField(root, Cp + "lastModifiedBy", form.LastModifiedBy, "最后修改者");
                    ApplyDateField(root, Cp + "lastPrinted", form.LastPrinted, "最后打印时间", false);
                    ApplyRevisionField(root, form.Revision);
                    ApplyTextField(root, Cp + "version", form.Version, "版本");

                    return SerializeXml(document);
                });

            ApplyModifiedAtEnd(workingOutputPath, form.Modified);

            if (samePath)
            {
                File.Copy(workingOutputPath, outputPath, overwrite: true);
            }

            return outputPath;
        }
        finally
        {
            if (samePath && File.Exists(workingOutputPath))
            {
                File.Delete(workingOutputPath);
            }
        }
    }

    public string ClearTotalEditingTime(string inputPath, string outputPath)
    {
        var sourcePath = RequireExistingFile(inputPath);
        var targetPath = ResolveOutputPath(sourcePath, outputPath, "_cleaned");
        var samePath = PathsEqual(sourcePath, targetPath);
        var workingOutputPath = samePath ? CreateTemporarySiblingDocxPath(sourcePath) : targetPath;

        try
        {
            RewritePackage(
                sourcePath,
                workingOutputPath,
                (entry, stream) =>
                {
                    if (string.Equals(entry.FullName, CoreXmlPath, StringComparison.Ordinal))
                    {
                        var document = XDocument.Load(stream, LoadOptions.PreserveWhitespace);
                        var root = document.Root ?? throw new InvalidOperationException("core.xml 格式无效。");
                        SetOptionalElementValue(root, Cp + "totalTime", "0");
                        return SerializeXml(document);
                    }

                    if (string.Equals(entry.FullName, AppXmlPath, StringComparison.Ordinal))
                    {
                        var document = XDocument.Load(stream, LoadOptions.PreserveWhitespace);
                        var root = document.Root ?? throw new InvalidOperationException("app.xml 格式无效。");
                        SetOptionalElementValue(root, Ap + "TotalTime", "0");
                        return SerializeXml(document);
                    }

                    return null;
                });

            if (samePath)
            {
                File.Copy(workingOutputPath, targetPath, overwrite: true);
            }

            return targetPath;
        }
        finally
        {
            if (samePath && File.Exists(workingOutputPath))
            {
                File.Delete(workingOutputPath);
            }
        }
    }

    public CoreMetadataFormData CreateEditableForm(string docxPath)
    {
        var snapshot = ReadCoreMetadata(docxPath);

        return new CoreMetadataFormData
        {
            InputPath = Path.GetFullPath(docxPath),
            OutputPath = ResolveOutputPath(docxPath, string.Empty, "_updated"),
            Title = snapshot.Title,
            Subject = snapshot.Subject,
            Author = snapshot.Author,
            Category = snapshot.Category,
            Comments = snapshot.Comments,
            ContentStatus = snapshot.ContentStatus,
            Created = FormatDate(snapshot.CreatedUtc),
            Identifier = snapshot.Identifier,
            Keywords = snapshot.Keywords,
            Language = snapshot.Language,
            LastModifiedBy = snapshot.LastModifiedBy,
            LastPrinted = FormatDate(snapshot.LastPrintedUtc),
            Modified = FormatDate(snapshot.ModifiedUtc),
            Revision = snapshot.Revision,
            Version = snapshot.Version
        };
    }

    public string BuildDisplayReport(DocumentInspectionResult result, string docxPath)
    {
        ArgumentNullException.ThrowIfNull(result);

        var builder = new StringBuilder();
        var core = result.CoreMetadata;
        var fileTimes = result.FileTimes;

        builder.AppendLine($"文件: {Path.GetFullPath(docxPath)}");
        builder.AppendLine();
        builder.AppendLine("核心元数据:");
        builder.AppendLine($"标题: {core.Title}");
        builder.AppendLine($"主题: {core.Subject}");
        builder.AppendLine($"作者: {core.Author}");
        builder.AppendLine($"分类: {core.Category}");
        builder.AppendLine($"备注: {core.Comments}");
        builder.AppendLine($"内容状态: {core.ContentStatus}");
        builder.AppendLine($"创建时间: {FormatDate(core.CreatedUtc)}");
        builder.AppendLine($"标识符: {core.Identifier}");
        builder.AppendLine($"关键词: {core.Keywords}");
        builder.AppendLine($"语言: {core.Language}");
        builder.AppendLine($"最后修改者: {core.LastModifiedBy}");
        builder.AppendLine($"最后打印时间: {FormatDate(core.LastPrintedUtc)}");
        builder.AppendLine($"修改时间: {FormatDate(core.ModifiedUtc)}");
        builder.AppendLine($"修订号: {core.Revision}");
        builder.AppendLine($"版本: {core.Version}");
        builder.AppendLine();
        builder.AppendLine("扩展元数据:");
        builder.AppendLine(result.TotalEditingTimeMinutes.HasValue
            ? $"Total Editing Time: {result.TotalEditingTimeMinutes.Value} 分钟"
            : "Total Editing Time: ");
        builder.AppendLine();
        builder.AppendLine("文件系统时间:");
        builder.AppendLine($"创建时间: {FormatDate(fileTimes.CreationTime)}");
        builder.AppendLine($"修改时间: {FormatDate(fileTimes.ModifiedTime)}");
        builder.AppendLine($"访问时间: {FormatDate(fileTimes.AccessedTime)}");
        builder.AppendLine($"状态变更时间: {FormatDate(fileTimes.ChangedTime)}");

        return builder.ToString();
    }

    private static void RewritePackage(
        string sourcePath,
        string outputPath,
        Func<ZipArchiveEntry, Stream, byte[]?> entryTransformer)
    {
        using var sourceArchive = ZipFile.OpenRead(sourcePath);
        using var outputStream = new FileStream(outputPath, FileMode.Create, FileAccess.ReadWrite, FileShare.None);
        using var outputArchive = new ZipArchive(outputStream, ZipArchiveMode.Create);

        foreach (var entry in sourceArchive.Entries)
        {
            var newEntry = outputArchive.CreateEntry(entry.FullName, CompressionLevel.Optimal);
            newEntry.LastWriteTime = entry.LastWriteTime;

            using var entryInputStream = entry.Open();
            using var entryOutputStream = newEntry.Open();
            var replacement = entryTransformer(entry, entryInputStream);

            if (replacement is null)
            {
                entryInputStream.CopyTo(entryOutputStream);
            }
            else
            {
                entryOutputStream.Write(replacement, 0, replacement.Length);
            }
        }
    }

    private static void ApplyTextField(XElement root, XName name, string value, string fieldName)
    {
        value = value.Trim();
        if (value.Length > 255)
        {
            throw new InvalidOperationException($"{fieldName} 超过 255 个字符。");
        }

        SetOptionalElementValue(root, name, value);
    }

    private static void ApplyRevisionField(XElement root, string revisionText)
    {
        revisionText = revisionText.Trim();

        if (string.IsNullOrWhiteSpace(revisionText))
        {
            RemoveElement(root, Cp + "revision");
            return;
        }

        if (!int.TryParse(revisionText, out var revision) || revision < 1)
        {
            throw new InvalidOperationException("修订号必须是正整数。");
        }

        SetOptionalElementValue(root, Cp + "revision", revision.ToString(CultureInfo.InvariantCulture));
    }

    private static void ApplyDateField(XElement root, XName name, string value, string fieldName, bool requireW3cType)
    {
        value = value.Trim();
        if (string.IsNullOrWhiteSpace(value))
        {
            RemoveElement(root, name);
            return;
        }

        var utcValue = ParseInputDate(value, fieldName);
        var element = GetOrAddElement(root, name);
        element.Value = utcValue.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", CultureInfo.InvariantCulture);

        if (requireW3cType)
        {
            element.SetAttributeValue(Xsi + "type", "dcterms:W3CDTF");
        }
        else
        {
            element.Attributes(Xsi + "type").Remove();
        }
    }

    private static void ApplyModifiedAtEnd(string docxPath, string modifiedValue)
    {
        var tempPath = CreateTemporarySiblingDocxPath(docxPath);

        try
        {
            DateTimeOffset? modifiedUtc = null;
            if (!string.IsNullOrWhiteSpace(modifiedValue))
            {
                modifiedUtc = ParseInputDate(modifiedValue.Trim(), "修改时间");
            }

            RewritePackage(
                docxPath,
                tempPath,
                (entry, stream) =>
                {
                    if (!string.Equals(entry.FullName, CoreXmlPath, StringComparison.Ordinal))
                    {
                        return null;
                    }

                    var document = XDocument.Load(stream, LoadOptions.PreserveWhitespace);
                    var root = document.Root ?? throw new InvalidOperationException("core.xml 格式无效。");

                    if (modifiedUtc.HasValue)
                    {
                        var element = GetOrAddElement(root, Dcterms + "modified");
                        element.Value = modifiedUtc.Value.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", CultureInfo.InvariantCulture);
                        element.SetAttributeValue(Xsi + "type", "dcterms:W3CDTF");
                    }
                    else
                    {
                        RemoveElement(root, Dcterms + "modified");
                    }

                    return SerializeXml(document);
                });

            File.Copy(tempPath, docxPath, overwrite: true);

            if (modifiedUtc.HasValue)
            {
                File.SetLastWriteTimeUtc(docxPath, modifiedUtc.Value.UtcDateTime);
                File.SetLastAccessTimeUtc(docxPath, modifiedUtc.Value.UtcDateTime);
            }
        }
        finally
        {
            if (File.Exists(tempPath))
            {
                File.Delete(tempPath);
            }
        }
    }

    private static int? ReadTotalEditingTime(string docxPath)
    {
        using var archive = ZipFile.OpenRead(docxPath);
        var entry = archive.GetEntry(AppXmlPath);
        if (entry is null)
        {
            return null;
        }

        using var stream = entry.Open();
        var document = XDocument.Load(stream, LoadOptions.PreserveWhitespace);
        var root = document.Root;
        var text = root?.Element(Ap + "TotalTime")?.Value?.Trim();

        return int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out var minutes)
            ? minutes
            : null;
    }

    private static FileTimeSnapshot ReadFileTimes(string docxPath)
    {
        return new FileTimeSnapshot
        {
            CreationTime = ToDateTimeOffsetOrNull(File.GetCreationTimeUtc(docxPath)),
            ModifiedTime = ToDateTimeOffsetOrNull(File.GetLastWriteTimeUtc(docxPath)),
            AccessedTime = ToDateTimeOffsetOrNull(File.GetLastAccessTimeUtc(docxPath)),
            ChangedTime = TryReadChangedTime(docxPath)
        };
    }

    private static DateTimeOffset? TryReadChangedTime(string docxPath)
    {
        var isMac = OperatingSystem.IsMacOS();
        var isLinux = OperatingSystem.IsLinux();

        if (!isMac && !isLinux)
        {
            return null;
        }

        var formatArg = isMac ? "%c" : "%Z";
        var startInfo = new System.Diagnostics.ProcessStartInfo
        {
            FileName = "stat",
            RedirectStandardOutput = true,
            RedirectStandardError = true
        };
        startInfo.ArgumentList.Add(isMac ? "-f" : "-c");
        startInfo.ArgumentList.Add(formatArg);
        startInfo.ArgumentList.Add(docxPath);

        using var process = System.Diagnostics.Process.Start(startInfo);
        if (process is null)
        {
            return null;
        }

        var output = process.StandardOutput.ReadToEnd().Trim();
        process.WaitForExit();

        if (process.ExitCode != 0)
        {
            return null;
        }

        return long.TryParse(output, NumberStyles.Integer, CultureInfo.InvariantCulture, out var epoch)
            ? DateTimeOffset.FromUnixTimeSeconds(epoch)
            : null;
    }

    private static string ResolveOutputPath(string inputPath, string outputPath, string suffix)
    {
        if (!string.IsNullOrWhiteSpace(outputPath))
        {
            return Path.GetFullPath(outputPath.Trim());
        }

        var directory = Path.GetDirectoryName(Path.GetFullPath(inputPath)) ?? Directory.GetCurrentDirectory();
        var fileName = Path.GetFileNameWithoutExtension(inputPath);
        var extension = Path.GetExtension(inputPath);
        return Path.Combine(directory, $"{fileName}{suffix}{extension}");
    }

    private static string CreateTemporarySiblingDocxPath(string docxPath)
    {
        var directory = Path.GetDirectoryName(Path.GetFullPath(docxPath)) ?? Directory.GetCurrentDirectory();
        var fileName = Path.GetFileNameWithoutExtension(docxPath);
        var extension = Path.GetExtension(docxPath);
        return Path.Combine(directory, $"{fileName}_{Guid.NewGuid():N}{extension}");
    }

    private static bool PathsEqual(string left, string right)
    {
        return string.Equals(
            Path.GetFullPath(left),
            Path.GetFullPath(right),
            OperatingSystem.IsWindows() ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal);
    }

    private static string RequireExistingFile(string path)
    {
        if (string.IsNullOrWhiteSpace(path))
        {
            throw new InvalidOperationException("文件路径不能为空。");
        }

        var fullPath = Path.GetFullPath(path.Trim());
        if (!File.Exists(fullPath))
        {
            throw new FileNotFoundException($"文件不存在: {fullPath}");
        }

        return fullPath;
    }

    private static DateTimeOffset ParseInputDate(string value, string fieldName)
    {
        foreach (var format in AcceptedInputFormats)
        {
            if (DateTimeOffset.TryParseExact(
                value,
                format,
                CultureInfo.InvariantCulture,
                DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal,
                out var parsed))
            {
                return parsed.ToUniversalTime();
            }
        }

        throw new InvalidOperationException(
            $"{fieldName} 格式错误，请使用 YYYY-MM-DD、YYYY-MM-DD HH:MM:SS、YYYYMMDD 或 YYYYMMDDHHMMSS。");
    }

    private static string FormatDate(DateTimeOffset? value)
    {
        return value?.ToUniversalTime().ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture) ?? string.Empty;
    }

    private static string ReadText(XElement root, XName name)
    {
        return root.Element(name)?.Value ?? string.Empty;
    }

    private static DateTimeOffset? ReadDate(XElement root, XName name)
    {
        var rawValue = root.Element(name)?.Value?.Trim();
        if (string.IsNullOrWhiteSpace(rawValue))
        {
            return null;
        }

        if (DateTimeOffset.TryParse(
                rawValue,
                CultureInfo.InvariantCulture,
                DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal,
                out var parsed))
        {
            return parsed.ToUniversalTime();
        }

        return null;
    }

    private static XElement GetOrAddElement(XElement root, XName name)
    {
        var element = root.Element(name);
        if (element is not null)
        {
            return element;
        }

        element = new XElement(name);
        root.Add(element);
        return element;
    }

    private static void SetOptionalElementValue(XElement root, XName name, string value)
    {
        if (string.IsNullOrWhiteSpace(value))
        {
            RemoveElement(root, name);
            return;
        }

        var element = GetOrAddElement(root, name);
        element.Value = value;
    }

    private static void RemoveElement(XElement root, XName name)
    {
        root.Element(name)?.Remove();
    }

    private static byte[] SerializeXml(XDocument document)
    {
        using var memoryStream = new MemoryStream();
        document.Save(memoryStream);
        return memoryStream.ToArray();
    }

    private static DateTimeOffset? ToDateTimeOffsetOrNull(DateTime utcValue)
    {
        if (utcValue == DateTime.MinValue || utcValue == DateTime.MaxValue)
        {
            return null;
        }

        return new DateTimeOffset(DateTime.SpecifyKind(utcValue, DateTimeKind.Utc));
    }
}
