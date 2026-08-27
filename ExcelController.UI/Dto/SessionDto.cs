namespace ExcelController.UI.Dto;

public sealed record OpenFileResult(
    string file_path,
    string file_name,
    List<string> sheet_names,
    string? current_sheet);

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
    List<string> sheet_names);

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

public sealed record HiddenRowsResult(int hidden_count);

public sealed record InsertedRowsResult(List<List<object>> inserted);

public sealed record DuplicatesResult(Dictionary<string, List<int>> duplicates);

public sealed record DeletedRowsResult(int deleted_count);

public sealed record ColumnMapResult(
    bool scan_ok,
    Dictionary<string, List<int>> column_map,
    Dictionary<string, int> quantities,
    List<string> multi_column_sizes,
    int box_column_count,
    string status);

public sealed record FieldValueResult(string? po, string? color);

public sealed record FieldUpdateResult(int updated_count);

public sealed record ValidationResult(bool valid, string message);

public sealed record BoxExportResult(
    string status,
    string sheet_name,
    bool is_complete,
    int max_box,
    List<int> missing,
    string message);

public sealed record BoxRangesResult(Dictionary<string, List<List<int>>> box_ranges);

public sealed record WriteResult(
    string mode,
    int written_count,
    int? columns_used,
    List<string> skipped_sizes,
    string message,
    string status);

public sealed record AutoSaveResult(bool saved, string? status, int? written_count);

public sealed record QuantitiesResult(Dictionary<string, object?> quantities);

public sealed record ItemsPerBoxResult(int? items_per_box);

public sealed record TotalQtyResult(int? total_qty);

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
    bool quantity_mismatch);

public sealed record PdfImportResult(
    int written_count,
    int hidden_count,
    List<List<object>> inserted,
    string status,
    string message);

public sealed record ValidationError(string size, string code, string message);

public sealed record ValidateQuantitiesResult(ValidationError? error);
