# DocxSmith.Desktop

一个基于 `Avalonia UI` 和 `.NET 8` 的桌面工具，用来读取、修改和清理 `DOCX` 文档元数据，并同步文件时间。

## Features

- 读取 `DOCX` 核心元数据
- 写入常见核心元数据字段
- 清理 `Total Editing Time`
- 同步文件的 `atime`、`mtime` 和可恢复的 `creation time`

## Tech Stack

- `.NET 8`
- `Avalonia 11`
- `LINQ to XML`

## Quick Start

```bash
dotnet restore
dotnet run
```

构建项目：

```bash
dotnet build
```

## Project Structure

```text
DocxSmith.Desktop/
├── MainWindow.axaml
├── MainWindow.axaml.cs
├── Services/
├── Models/
└── DocxSmith.Desktop.csproj
```

## Notes

- 当前主要面向 `*.docx` 文件
- 写入和清理操作默认生成新的输出文件
- macOS 下 `creation time` 的恢复依赖系统能力和本机工具链

