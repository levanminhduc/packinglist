namespace ExcelController.UI.Dto;

public sealed record OpenFileResult(
    string file_path,
    string file_name,
    List<string> sheet_names,
    string? current_sheet,
    string? remembered_sheet = null);

public sealed record SheetListResult(
    List<string> sheet_names,
    string? current_sheet);

public sealed record SwitchSheetResult(string? current_sheet);

public sealed record CopySheetResult(
    string new_sheet_name,
    List<string> sheet_names,
    string? current_sheet);

public sealed record PrepareCopiedSheetResult(
    string? current_sheet,
    int cleared_count,
    List<string> sheet_names,
    string? warning = null);

public sealed record HeaderInfo(
    string file_path,
    string file_name,
    string ma_hang,
    string? current_sheet,
    string po,
    string color);

public sealed record PollResult(
    List<string>? sizes,
    List<string>? sheet_names,
    string? current_sheet,
    bool? workbook_alive,
    string? error_code);

public sealed record ScanSizesResult(List<string> sizes, int end_row);

public sealed record DuplicatesResult(Dictionary<string, List<int>> duplicates);

public sealed record DeletedRowsResult(int deleted_count);

public sealed record ColumnMapResult(
    bool scan_ok,
    Dictionary<string, List<int>> column_map,
    Dictionary<string, int> quantities,
    List<string> multi_column_sizes,
    int box_column_count,
    string status);

public sealed record BoxExportResult(
    string status,
    string sheet_name,
    bool is_complete,
    int max_box,
    List<int> missing,
    string message);

public sealed record ConfigResult(SizeFilterValues size_filter);

public sealed record SizeFilterValues(
    string column,
    int start_row,
    int end_row,
    string sheet_name);

public sealed record AutoSaveResult(bool saved, string? status, int? written_count);

public sealed record ItemsPerBoxResult(int? items_per_box);

public sealed record BoxSummaryResult(
    int total_qty,
    int? items_per_box,
    int total_boxes,
    int full_boxes,
    int combined_boxes,
    List<SizeAllocationDto> allocations,
    List<CombinedCartonDto> combined_cartons);

public sealed record SizeAllocationDto(
    string size,
    int total_pcs,
    int full_boxes,
    int full_qty,
    int remainder);

public sealed record CombinedCartonDto(
    List<string> sizes,
    Dictionary<string, int> quantities,
    int total_pcs,
    bool is_full);

public sealed record PdfParseResult(
    string raw_po,
    string po_number,
    string color_code,
    Dictionary<string, int> size_quantities,
    int total_quantity,
    string source_file,
    int? ordertotal_from_pdf,
    bool quantity_mismatch,
    string? style_code = null,
    string? workbook_style = null,
    bool style_mismatch = false);

public sealed record PdfImportResult(
    int written_count,
    int hidden_count,
    List<List<object>> inserted,
    string status,
    string message);

public sealed record PdfStyleMismatchItem(
    string file_name,
    string style_code);

public sealed record PdfBatchCheckResult(
    string? workbook_style,
    List<PdfStyleMismatchItem> mismatched,
    int matched_count,
    string message);

public sealed record PdfBatchItem(
    string file_name,
    string status,
    string? po_number,
    string? sheet_name,
    string? box_sheet_name,
    string? failed_step,
    string? error,
    List<string> warnings);

public sealed record PdfBatchResult(
    List<PdfBatchItem> items,
    int done_count,
    int failed_count,
    string status,
    string message,
    List<string> sheet_names,
    string? current_sheet);
