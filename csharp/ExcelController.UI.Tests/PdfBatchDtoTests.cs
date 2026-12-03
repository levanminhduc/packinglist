using System.Text.Json;
using ExcelController.UI.Dto;
using Xunit;

namespace ExcelController.UI.Tests;

public class PdfBatchDtoTests
{
    private static readonly JsonSerializerOptions Options = new()
    {
        PropertyNameCaseInsensitive = true,
    };

    private const string BatchJson = """
        {
          "items": [
            {
              "file_name": "a.pdf",
              "status": "ok",
              "po_number": "9013568",
              "sheet_name": "9013568",
              "box_sheet_name": "9013568 - DS thung",
              "failed_step": null,
              "error": null,
              "warnings": []
            },
            {
              "file_name": "b.pdf",
              "status": "warning",
              "po_number": "9013570",
              "sheet_name": "9013570 (2)",
              "box_sheet_name": "9013570 (2) - DS thung",
              "warnings": ["Tổng số lượng lệch Order total"]
            },
            {
              "file_name": "c.pdf",
              "status": "failed",
              "failed_step": "Đọc PDF",
              "error": "Không đọc được file",
              "warnings": []
            }
          ],
          "done_count": 2,
          "failed_count": 1,
          "status": "partial",
          "message": "Đã xong 2/3 PDF",
          "sheet_names": ["GOC", "9013568", "9013570 (2)"],
          "current_sheet": "9013570 (2)"
        }
        """;

    [Fact]
    public void PdfBatchResultDeserialisesCountsMessageAndSheets()
    {
        var result = JsonSerializer.Deserialize<PdfBatchResult>(BatchJson, Options);

        Assert.NotNull(result);
        Assert.Equal(2, result!.done_count);
        Assert.Equal(1, result.failed_count);
        Assert.Equal("partial", result.status);
        Assert.Equal("Đã xong 2/3 PDF", result.message);
        Assert.Equal(new[] { "GOC", "9013568", "9013570 (2)" }, result.sheet_names);
        Assert.Equal("9013570 (2)", result.current_sheet);
        Assert.Equal(3, result.items.Count);
    }

    [Fact]
    public void PdfBatchItemDeserialisesAnOkItem()
    {
        var result = JsonSerializer.Deserialize<PdfBatchResult>(BatchJson, Options)!;

        var item = result.items[0];
        Assert.Equal("a.pdf", item.file_name);
        Assert.Equal("ok", item.status);
        Assert.Equal("9013568", item.po_number);
        Assert.Equal("9013568", item.sheet_name);
        Assert.Equal("9013568 - DS thung", item.box_sheet_name);
        Assert.Null(item.failed_step);
        Assert.Null(item.error);
        Assert.Empty(item.warnings);
    }

    [Fact]
    public void PdfBatchItemDeserialisesWarningsOfAWarningItem()
    {
        var result = JsonSerializer.Deserialize<PdfBatchResult>(BatchJson, Options)!;

        var item = result.items[1];
        Assert.Equal("warning", item.status);
        Assert.Equal("9013570 (2)", item.sheet_name);
        Assert.Equal(new[] { "Tổng số lượng lệch Order total" }, item.warnings);
    }

    [Fact]
    public void PdfBatchItemDeserialisesAFailedItemWithoutSheetNames()
    {
        var result = JsonSerializer.Deserialize<PdfBatchResult>(BatchJson, Options)!;

        var item = result.items[2];
        Assert.Equal("failed", item.status);
        Assert.Equal("Đọc PDF", item.failed_step);
        Assert.Equal("Không đọc được file", item.error);
        Assert.Null(item.sheet_name);
        Assert.Null(item.box_sheet_name);
        Assert.Null(item.po_number);
    }

    [Fact]
    public void PdfBatchResultAcceptsANullCurrentSheet()
    {
        const string json = """
            {"items": [], "done_count": 0, "failed_count": 0, "status": "ok",
             "message": "", "sheet_names": ["GOC"], "current_sheet": null}
            """;

        var result = JsonSerializer.Deserialize<PdfBatchResult>(json, Options)!;

        Assert.Null(result.current_sheet);
        Assert.Empty(result.items);
    }

    [Fact]
    public void OpenFileResultReadsTheRememberedSheetWhenPresent()
    {
        const string json = """
            {"file_path": "D:/a/6012.xlsx", "file_name": "6012.xlsx",
             "sheet_names": ["GOC", "9013501"], "current_sheet": "9013501",
             "remembered_sheet": "9013501"}
            """;

        var result = JsonSerializer.Deserialize<OpenFileResult>(json, Options)!;

        Assert.Equal("9013501", result.remembered_sheet);
        Assert.Equal("9013501", result.current_sheet);
    }

    [Fact]
    public void OpenFileResultReadsANullRememberedSheet()
    {
        const string json = """
            {"file_path": "D:/a/6012.xlsx", "file_name": "6012.xlsx",
             "sheet_names": ["GOC"], "current_sheet": "GOC",
             "remembered_sheet": null}
            """;

        var result = JsonSerializer.Deserialize<OpenFileResult>(json, Options)!;

        Assert.Null(result.remembered_sheet);
    }

    [Fact]
    public void OpenFileResultWithoutTheRememberedSheetFieldStillDeserialises()
    {
        const string json = """
            {"file_path": "D:/a/6012.xlsx", "file_name": "6012.xlsx",
             "sheet_names": ["GOC"], "current_sheet": "GOC"}
            """;

        var result = JsonSerializer.Deserialize<OpenFileResult>(json, Options)!;

        Assert.Null(result.remembered_sheet);
        Assert.Equal("6012.xlsx", result.file_name);
        Assert.Equal(new[] { "GOC" }, result.sheet_names);
    }
}
