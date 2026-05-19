using Avalonia.Controls;
using Avalonia.Interactivity;
using Avalonia.Platform.Storage;
using DocxSmith.Desktop.Models;
using DocxSmith.Desktop.Services;

namespace DocxSmith.Desktop;

public partial class MainWindow : Window
{
    private readonly DocxMetadataService _docxMetadataService = new();
    private readonly FileTimeService _fileTimeService = new();

    private enum WorkspaceSection
    {
        Read,
        Write,
        Clean,
        FileTimes
    }

    public MainWindow()
    {
        InitializeComponent();
        ShowSection(WorkspaceSection.Read);
        AppendLog("DocxSmith 已启动。");
    }

    private void OnShowReadSection(object? sender, RoutedEventArgs e) => ShowSection(WorkspaceSection.Read);

    private void OnShowWriteSection(object? sender, RoutedEventArgs e) => ShowSection(WorkspaceSection.Write);

    private void OnShowCleanSection(object? sender, RoutedEventArgs e) => ShowSection(WorkspaceSection.Clean);

    private void OnShowFileTimesSection(object? sender, RoutedEventArgs e) => ShowSection(WorkspaceSection.FileTimes);

    private async void OnBrowseReadInput(object? sender, RoutedEventArgs e)
    {
        var path = await PickOpenDocxPathAsync();
        if (path is not null)
        {
            ReadInputPathTextBox.Text = path;
        }
    }

    private async void OnBrowseWriteInput(object? sender, RoutedEventArgs e)
    {
        var path = await PickOpenDocxPathAsync();
        if (path is not null)
        {
            WriteInputPathTextBox.Text = path;
        }
    }

    private async void OnBrowseWriteOutput(object? sender, RoutedEventArgs e)
    {
        var path = await PickSaveDocxPathAsync(WriteOutputPathTextBox.Text);
        if (path is not null)
        {
            WriteOutputPathTextBox.Text = path;
        }
    }

    private async void OnBrowseCleanInput(object? sender, RoutedEventArgs e)
    {
        var path = await PickOpenDocxPathAsync();
        if (path is not null)
        {
            CleanInputPathTextBox.Text = path;
        }
    }

    private async void OnBrowseCleanOutput(object? sender, RoutedEventArgs e)
    {
        var path = await PickSaveDocxPathAsync(CleanOutputPathTextBox.Text);
        if (path is not null)
        {
            CleanOutputPathTextBox.Text = path;
        }
    }

    private async void OnBrowseFileTimesSource(object? sender, RoutedEventArgs e)
    {
        var path = await PickOpenAnyFilePathAsync();
        if (path is not null)
        {
            FileTimesSourcePathTextBox.Text = path;
        }
    }

    private async void OnBrowseFileTimesTarget(object? sender, RoutedEventArgs e)
    {
        var path = await PickOpenAnyFilePathAsync();
        if (path is not null)
        {
            FileTimesTargetPathTextBox.Text = path;
        }
    }

    private void OnReadMetadata(object? sender, RoutedEventArgs e)
    {
        RunAction(() =>
        {
            var result = _docxMetadataService.ReadDocument(ReadInputPathTextBox.Text ?? string.Empty);
            ReadReportTextBox.Text = _docxMetadataService.BuildDisplayReport(result, ReadInputPathTextBox.Text ?? string.Empty);
            SetStatus("已读取元数据。");
        });
    }

    private void OnLoadWriteMetadata(object? sender, RoutedEventArgs e)
    {
        RunAction(() =>
        {
            var form = _docxMetadataService.CreateEditableForm(WriteInputPathTextBox.Text ?? string.Empty);
            ApplyWriteForm(form);
            SetStatus("已把当前元数据载入表单。");
        });
    }

    private void OnWriteMetadata(object? sender, RoutedEventArgs e)
    {
        RunAction(() =>
        {
            var outputPath = _docxMetadataService.WriteCoreMetadata(ReadWriteForm());
            WriteOutputPathTextBox.Text = outputPath;
            SetStatus($"核心元数据已写入: {outputPath}");
        });
    }

    private void OnCleanTotalEditingTime(object? sender, RoutedEventArgs e)
    {
        RunAction(() =>
        {
            var outputPath = _docxMetadataService.ClearTotalEditingTime(
                CleanInputPathTextBox.Text ?? string.Empty,
                CleanOutputPathTextBox.Text ?? string.Empty);
            CleanOutputPathTextBox.Text = outputPath;
            SetStatus($"已清理 Total Editing Time: {outputPath}");
        });
    }

    private void OnSyncFileTimes(object? sender, RoutedEventArgs e)
    {
        RunAction(() =>
        {
            var result = _fileTimeService.CopyTimes(new FileTimeSyncRequest
            {
                SourcePath = FileTimesSourcePathTextBox.Text ?? string.Empty,
                TargetPath = FileTimesTargetPathTextBox.Text ?? string.Empty
            });

            SetStatus(string.Join(" ", result.Messages));
        });
    }

    private void RunAction(Action action)
    {
        try
        {
            action();
        }
        catch (Exception ex)
        {
            SetStatus(ex.Message);
        }
    }

    private void SetStatus(string message)
    {
        StatusTextBlock.Text = message;
        AppendLog(message);
    }

    private void ShowSection(WorkspaceSection section)
    {
        ReadSection.IsVisible = section == WorkspaceSection.Read;
        WriteSection.IsVisible = section == WorkspaceSection.Write;
        CleanSection.IsVisible = section == WorkspaceSection.Clean;
        FileTimesSection.IsVisible = section == WorkspaceSection.FileTimes;

        switch (section)
        {
            case WorkspaceSection.Read:
                SectionTitleTextBlock.Text = "读取元数据";
                SectionHintTextBlock.Text = "查看当前 DOCX 的核心元数据、编辑时间和文件时间";
                break;
            case WorkspaceSection.Write:
                SectionTitleTextBlock.Text = "写入核心元数据";
                SectionHintTextBlock.Text = "编辑并写回核心元数据，modified 会在最后一步保存";
                break;
            case WorkspaceSection.Clean:
                SectionTitleTextBlock.Text = "清理编辑时间";
                SectionHintTextBlock.Text = "把 Total Editing Time 重置为 0";
                break;
            case WorkspaceSection.FileTimes:
                SectionTitleTextBlock.Text = "同步文件时间";
                SectionHintTextBlock.Text = "复制源文件的 atime、mtime 和可恢复的 creation time";
                break;
        }

        SetNavState(ReadNavButton, section == WorkspaceSection.Read);
        SetNavState(WriteNavButton, section == WorkspaceSection.Write);
        SetNavState(CleanNavButton, section == WorkspaceSection.Clean);
        SetNavState(FileTimesNavButton, section == WorkspaceSection.FileTimes);
    }

    private static void SetNavState(Button button, bool isActive)
    {
        if (isActive)
        {
            if (!button.Classes.Contains("nav-active"))
            {
                button.Classes.Add("nav-active");
            }
        }
        else
        {
            button.Classes.Remove("nav-active");
        }
    }

    private void AppendLog(string message)
    {
        var current = LogTextBox.Text ?? string.Empty;
        var line = $"[{DateTime.Now:HH:mm:ss}] {message}";
        LogTextBox.Text = string.IsNullOrWhiteSpace(current) ? line : $"{current}{Environment.NewLine}{line}";
        LogTextBox.CaretIndex = LogTextBox.Text?.Length ?? 0;
    }

    private CoreMetadataFormData ReadWriteForm()
    {
        return new CoreMetadataFormData
        {
            InputPath = WriteInputPathTextBox.Text ?? string.Empty,
            OutputPath = WriteOutputPathTextBox.Text ?? string.Empty,
            Title = TitleTextBox.Text ?? string.Empty,
            Subject = SubjectTextBox.Text ?? string.Empty,
            Author = AuthorTextBox.Text ?? string.Empty,
            Category = CategoryTextBox.Text ?? string.Empty,
            Comments = CommentsTextBox.Text ?? string.Empty,
            ContentStatus = ContentStatusTextBox.Text ?? string.Empty,
            Created = CreatedTextBox.Text ?? string.Empty,
            Identifier = IdentifierTextBox.Text ?? string.Empty,
            Keywords = KeywordsTextBox.Text ?? string.Empty,
            Language = LanguageTextBox.Text ?? string.Empty,
            LastModifiedBy = LastModifiedByTextBox.Text ?? string.Empty,
            LastPrinted = LastPrintedTextBox.Text ?? string.Empty,
            Modified = ModifiedTextBox.Text ?? string.Empty,
            Revision = RevisionTextBox.Text ?? string.Empty,
            Version = VersionTextBox.Text ?? string.Empty
        };
    }

    private void ApplyWriteForm(CoreMetadataFormData form)
    {
        WriteInputPathTextBox.Text = form.InputPath;
        WriteOutputPathTextBox.Text = form.OutputPath;
        TitleTextBox.Text = form.Title;
        SubjectTextBox.Text = form.Subject;
        AuthorTextBox.Text = form.Author;
        CategoryTextBox.Text = form.Category;
        CommentsTextBox.Text = form.Comments;
        ContentStatusTextBox.Text = form.ContentStatus;
        CreatedTextBox.Text = form.Created;
        IdentifierTextBox.Text = form.Identifier;
        KeywordsTextBox.Text = form.Keywords;
        LanguageTextBox.Text = form.Language;
        LastModifiedByTextBox.Text = form.LastModifiedBy;
        LastPrintedTextBox.Text = form.LastPrinted;
        ModifiedTextBox.Text = form.Modified;
        RevisionTextBox.Text = form.Revision;
        VersionTextBox.Text = form.Version;
    }

    private async Task<string?> PickOpenDocxPathAsync()
    {
        var files = await StorageProvider.OpenFilePickerAsync(new FilePickerOpenOptions
        {
            Title = "选择 DOCX 文件",
            AllowMultiple = false,
            FileTypeFilter =
            [
                new FilePickerFileType("Word 文档")
                {
                    Patterns = ["*.docx"]
                }
            ]
        });

        return files.Count > 0 ? files[0].Path.LocalPath : null;
    }

    private async Task<string?> PickSaveDocxPathAsync(string? suggestedPath)
    {
        var suggestedName = string.IsNullOrWhiteSpace(suggestedPath)
            ? "output.docx"
            : Path.GetFileName(suggestedPath);

        var file = await StorageProvider.SaveFilePickerAsync(new FilePickerSaveOptions
        {
            Title = "选择输出 DOCX",
            SuggestedFileName = suggestedName,
            DefaultExtension = "docx",
            FileTypeChoices =
            [
                new FilePickerFileType("Word 文档")
                {
                    Patterns = ["*.docx"]
                }
            ]
        });

        return file?.Path.LocalPath;
    }

    private async Task<string?> PickOpenAnyFilePathAsync()
    {
        var files = await StorageProvider.OpenFilePickerAsync(new FilePickerOpenOptions
        {
            Title = "选择文件",
            AllowMultiple = false
        });

        return files.Count > 0 ? files[0].Path.LocalPath : null;
    }
}
