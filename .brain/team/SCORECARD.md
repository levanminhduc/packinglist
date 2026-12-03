# Agent scorecard
<!-- /go cập nhật nhẹ sau mỗi lần chạy; /retro rà lại. Số cộng dồn qua mọi việc (F- và B-). -->

Runs counted: 5   Last update: 2026-12-03

| Agent | Model·effort | Steps | Done first try | Escalated away | Verifier blockers | Blockers / step | PLAN_ISSUE (valid/invalid) |
|---|---|---|---|---|---|---|---|
| chore | haiku·low | 0 | 0 | 0 | 0 | — | — |
| tester | sonnet·medium | 8 | 8 | 0 | 0 | 0 | — |
| implementer | sonnet·medium | 21 | 20 | 1 | 5 | 0.24 | 1 / 0 |
| implementer-high | sonnet·high | 3 | 3 | 0 | 0 | 0 | — |
| doc-writer | sonnet·medium | 0 | 0 | 0 | 0 | — | — |
| orchestrator [opus] steps | session | 9 | 9 | — | 2 | 0.22 | — |

| Team metric | Value |
|---|---|
| Runs PASS at verify round 1 | 2 / 5 |
| Avg verify rounds | 1.8 |
| Runs STOPPED / FAIL | 0 |
| Bugs traced back to a DONE feature (/fix ghi) | 0 |
| debugger: reproduced / asked | 0 / 0 |

## History (mỗi run một dòng)
| Run | Result | Verify rounds | Escalations | Notes |
|---|---|---|---|---|
| F-012 | PASS | 1 | 0 | 9 bước, 0 blocker; 1 lần sửa spec (S3), S8 orchestrator làm thay implementer |
| F-013 | PASS | 3 | 0 | 8 bước; 2 blocker đều ở bước [opus] S6 (lưu tự động hẹn lại ghi nhầm chỗ; rồi mất lượt khi đổi tên sheet); 4 lần Amended contract nhỏ; test treo vì ToolTip static |
| F-014 | PASS | 2 | 1 | 9 bước; 3 blocker ở S4 / S7 (lệch frame khi header hỏng có body; flush lỗi im lặng khi thoát; bỏ bước xóa số khi đổi tên lỗi), sửa bằng implementer-high; S6 orchestrator làm thay implementer; S8 chạy trước S6 |
| F-016 | PASS | 1 | 1 | 5 bước, 0 blocker; S3 leo lên orchestrator vì test S1 đo PointToScreen trên form chưa Show; orchestrator chỉnh ô lưới sau khi xem ảnh render và sửa cách nhớ splitter |
| F-017 | PASS | 2 | 0 | 7 bước; 2 blocker ở S4 / S6 (cảnh báo của lô không tới người dùng; nhánh lỗi không tải lại sheet), sửa bằng tester + implementer-high; 1 PLAN_ISSUE cục bộ (test cũ khóa cứng LONG_RUNNING_METHODS); S5, S6 chạy song song với S1 |
