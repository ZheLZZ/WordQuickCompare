using System.Runtime.InteropServices;
using WordQuickCompare.Core.Infrastructure;
using WordQuickCompare.Core.Models;

namespace WordQuickCompare.Core.Engines;

internal static class OfficeAutomationSupport
{
    public static object OpenReadOnly(object documents, string path, bool allowCompatibilityFallback)
    {
        try
        {
            return ComInterop.Retry(() =>
            {
                dynamic collection = documents;
                return (object)collection.Open(
                    FileName: path,
                    ConfirmConversions: false,
                    ReadOnly: true,
                    AddToRecentFiles: false,
                    Visible: false,
                    OpenAndRepair: false,
                    NoEncodingDialog: true);
            });
        }
        catch (Exception exception) when (allowCompatibilityFallback && ComInterop.IsSignatureMismatch(exception))
        {
            return ComInterop.Retry(() =>
            {
                dynamic collection = documents;
                return (object)collection.Open(path, false, true, false);
            });
        }
    }

    public static void SaveAsDocx(object document, string outputPath, bool allowCompatibilityFallback)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(outputPath)
            ?? throw new ArgumentException("输出路径没有有效目录。", nameof(outputPath)));

        try
        {
            ComInterop.Retry(() =>
            {
                dynamic result = document;
                result.SaveAs2(FileName: outputPath, FileFormat: 12, AddToRecentFiles: false);
            });
        }
        catch (Exception exception) when (allowCompatibilityFallback && ComInterop.IsSignatureMismatch(exception))
        {
            ComInterop.Retry(() =>
            {
                dynamic result = document;
                result.SaveAs(outputPath, 12);
            });
        }

        if (!File.Exists(outputPath) || new FileInfo(outputPath).Length == 0)
        {
            throw new IOException("Office未能生成有效的对比结果文件。");
        }
    }

    public static CompareResult CreateFailure(string engineName, Exception rawException)
    {
        var exception = ComInterop.Unwrap(rawException);
        var hresult = exception is COMException comException ? comException.HResult : (int?)null;

        if (ComInterop.IsOfficeBusy(exception))
        {
            return CompareResult.Failed(
                engineName,
                "WPS或Word当前正忙，请稍后重试。",
                CompareFailureKind.OfficeBusy,
                hresult);
        }

        if (exception is UnauthorizedAccessException)
        {
            return CompareResult.Failed(
                engineName,
                "无法读取源文档或写入输出目录，请检查文件权限。",
                CompareFailureKind.AccessDenied,
                hresult);
        }

        if (exception is IOException)
        {
            return CompareResult.Failed(
                engineName,
                "无法保存对比结果，请检查输出目录权限和可用空间。",
                CompareFailureKind.SaveFailed,
                hresult);
        }

        if (exception is COMException)
        {
            return CompareResult.Failed(
                engineName,
                "文档可能已损坏、被加密、被独占占用或无法由Office打开。请确认文档中的修改已经保存。",
                CompareFailureKind.InvalidDocument,
                hresult);
        }

        return CompareResult.Failed(
            engineName,
            $"比较失败：{exception.Message}",
            CompareFailureKind.Unknown,
            hresult);
    }

    public static int GranularityValue(CompareGranularity granularity) =>
        granularity == CompareGranularity.Character ? 1 : 0;
}

