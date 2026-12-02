# Agent scorecard
<!-- /go cập nhật nhẹ sau mỗi lần chạy; /retro rà lại. Số cộng dồn qua mọi việc (F- và B-). -->

Runs counted: 4   Last update: 2026-12-02

| Agent | Model·effort | Steps | Done first try | Escalated away | Verifier blockers | Blockers / step | PLAN_ISSUE (valid/invalid) |
|---|---|---|---|---|---|---|---|
| chore | haiku·low | 0 | 0 | 0 | 0 | — | — |
| tester | sonnet·medium | 6 | 6 | 0 | 0 | 0 | — |
| implementer | sonnet·medium | 17 | 16 | 1 | 3 | 0.18 | — |
| implementer-high | sonnet·high | 1 | 1 | 0 | 0 | 0 | — |
| doc-writer | sonnet·medium | 0 | 0 | 0 | 0 | — | — |
| orchestrator [opus] steps | session | 8 | 8 | — | 2 | 0.25 | — |

| Team metric | Value |
|---|---|
| Runs PASS at verify round 1 | 2 / 4 |
| Avg verify rounds | 1.75 |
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
