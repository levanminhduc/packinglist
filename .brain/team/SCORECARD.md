# Agent scorecard
<!-- /go cập nhật nhẹ sau mỗi lần chạy; /retro rà lại. Số cộng dồn qua mọi việc (F- và B-). -->

Runs counted: 2   Last update: 2026-12-01

| Agent | Model·effort | Steps | Done first try | Escalated away | Verifier blockers | Blockers / step | PLAN_ISSUE (valid/invalid) |
|---|---|---|---|---|---|---|---|
| chore | haiku·low | 0 | 0 | 0 | 0 | — | — |
| tester | sonnet·medium | 2 | 2 | 0 | 0 | 0 | — |
| implementer | sonnet·medium | 10 | 10 | 0 | 0 | 0 | — |
| implementer-high | sonnet·high | 0 | 0 | 0 | 0 | — | — |
| doc-writer | sonnet·medium | 0 | 0 | 0 | 0 | — | — |
| orchestrator [opus] steps | session | 5 | 5 | — | 2 | 0.4 | — |

| Team metric | Value |
|---|---|
| Runs PASS at verify round 1 | 1 / 2 |
| Avg verify rounds | 2 |
| Runs STOPPED / FAIL | 0 |
| Bugs traced back to a DONE feature (/fix ghi) | 0 |
| debugger: reproduced / asked | 0 / 0 |

## History (mỗi run một dòng)
| Run | Result | Verify rounds | Escalations | Notes |
|---|---|---|---|---|
| F-012 | PASS | 1 | 0 | 9 bước, 0 blocker; 1 lần sửa spec (S3), S8 orchestrator làm thay implementer |
| F-013 | PASS | 3 | 0 | 8 bước; 2 blocker đều ở bước [opus] S6 (lưu tự động hẹn lại ghi nhầm chỗ; rồi mất lượt khi đổi tên sheet); 4 lần Amended contract nhỏ; test treo vì ToolTip static |
