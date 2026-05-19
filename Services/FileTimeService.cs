using System.Diagnostics;
using System.Globalization;
using DocxSmith.Desktop.Models;

namespace DocxSmith.Desktop.Services;

public sealed class FileTimeService
{
    public FileTimeSyncResult CopyTimes(FileTimeSyncRequest request)
    {
        ArgumentNullException.ThrowIfNull(request);

        var sourcePath = RequireExistingFile(request.SourcePath, "源文件");
        var targetPath = RequireExistingFile(request.TargetPath, "目标文件");

        var sourceAccessTime = File.GetLastAccessTimeUtc(sourcePath);
        var sourceWriteTime = File.GetLastWriteTimeUtc(sourcePath);
        var sourceCreationTime = File.GetCreationTimeUtc(sourcePath);

        File.SetLastAccessTimeUtc(targetPath, sourceAccessTime);
        File.SetLastWriteTimeUtc(targetPath, sourceWriteTime);

        var messages = new List<string> { "已恢复 mtime 和 atime。" };

        if (sourceCreationTime != DateTime.MinValue && sourceCreationTime != DateTime.MaxValue)
        {
            if (TrySetCreationTime(targetPath, sourceCreationTime, out var creationMessage))
            {
                messages.Add(creationMessage);
            }
            else if (!string.IsNullOrWhiteSpace(creationMessage))
            {
                messages.Add(creationMessage);
            }
        }
        else
        {
            messages.Add("源文件没有可用的 creation time。");
        }

        return new FileTimeSyncResult { Messages = messages };
    }

    private static bool TrySetCreationTime(string targetPath, DateTime creationTimeUtc, out string message)
    {
        try
        {
            File.SetCreationTimeUtc(targetPath, creationTimeUtc);
            message = "已尝试恢复 creation time。";
            return true;
        }
        catch
        {
            message = "creation time 未恢复成功。";

            if (OperatingSystem.IsMacOS() && TrySetCreationTimeWithSetFile(targetPath, creationTimeUtc, out message))
            {
                return true;
            }

            return false;
        }
    }

    private static bool TrySetCreationTimeWithSetFile(string targetPath, DateTime creationTimeUtc, out string message)
    {
        var command = FindMacCreationTimeCommand();
        if (command is null)
        {
            message = "未找到 SetFile，已跳过 creation time。";
            return false;
        }

        var (fileName, arguments) = command.Value;

        var formatted = creationTimeUtc.ToLocalTime().ToString("MM/dd/yyyy HH:mm:ss", CultureInfo.InvariantCulture);
        var startInfo = new ProcessStartInfo
        {
            FileName = fileName,
            RedirectStandardError = true,
            RedirectStandardOutput = true
        };

        foreach (var argument in arguments)
        {
            startInfo.ArgumentList.Add(argument);
        }

        startInfo.ArgumentList.Add("-d");
        startInfo.ArgumentList.Add(formatted);
        startInfo.ArgumentList.Add(targetPath);

        using var process = Process.Start(startInfo);
        if (process is null)
        {
            message = "无法启动 SetFile。";
            return false;
        }

        var stdOut = process.StandardOutput.ReadToEnd().Trim();
        var stdErr = process.StandardError.ReadToEnd().Trim();
        process.WaitForExit();

        if (process.ExitCode == 0)
        {
            message = "已尝试恢复 creation time。";
            return true;
        }

        message = !string.IsNullOrWhiteSpace(stdErr)
            ? $"creation time 未恢复成功: {stdErr}"
            : !string.IsNullOrWhiteSpace(stdOut)
                ? $"creation time 未恢复成功: {stdOut}"
                : "creation time 未恢复成功。";

        return false;
    }

    private static (string FileName, string[] Arguments)? FindMacCreationTimeCommand()
    {
        if (ToolExists("SetFile"))
        {
            return ("SetFile", Array.Empty<string>());
        }

        if (ToolExists("xcrun"))
        {
            return ("xcrun", ["SetFile"]);
        }

        return null;
    }

    private static bool ToolExists(string toolName)
    {
        var startInfo = new ProcessStartInfo
        {
            FileName = "which",
            RedirectStandardOutput = true,
            RedirectStandardError = true
        };
        startInfo.ArgumentList.Add(toolName);

        using var process = Process.Start(startInfo);
        if (process is null)
        {
            return false;
        }

        process.WaitForExit();
        return process.ExitCode == 0;
    }

    private static string RequireExistingFile(string path, string label)
    {
        if (string.IsNullOrWhiteSpace(path))
        {
            throw new InvalidOperationException($"{label}路径不能为空。");
        }

        var fullPath = Path.GetFullPath(path.Trim());
        if (!File.Exists(fullPath))
        {
            throw new FileNotFoundException($"{label}不存在: {fullPath}");
        }

        return fullPath;
    }
}
