# Lưu trữ test đối chiếu

Ba file này chạy được cho tới khi task 12.3 gỡ bản tkinter. Chúng lái thẳng
`ui/excel_realtime_controller.py` bằng một `self` giả rồi so từng lời gọi Excel với
đường backend mới, nên khi bản tkinter không còn thì chúng không chạy được nữa.

Giữ lại vì đây là **bằng chứng bản C# ghi Excel giống hệt bản cũ** tại thời điểm chuyển đổi —
không phải để chạy tiếp.

| File | Phủ gì |
|---|---|
| `test_quantity_reconciliation.py` | 23 test — bốn đường ghi số lượng (`_write_quantities_to_excel`, `_perform_auto_save`, bước 7 của `_execute_import`, `_input_size_quantities`), đủ cả nhánh phân bổ lẫn ghi thẳng, cùng mọi thông điệp từ chối |
| `test_box_reconciliation.py` | 13 test — `_export_box_list` sáu bước, gồm lùi bước khi paste gãy và xóa sheet dở dang |
| `test_auto_write_hide_after_import.py` | thứ tự các bước của `ImportProgressDialog` |

Muốn chạy lại: khôi phục bản tkinter bằng
`git checkout -- excel_realtime_controller.py excel_realtime_controller.spec ui/ tests/`
rồi chép ba file này về `tests/`.
