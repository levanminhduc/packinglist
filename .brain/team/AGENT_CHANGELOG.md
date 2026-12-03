# Agent changelog
<!-- Mỗi lần /retro apply ghi một dòng. Dùng để đánh giá lại sau ≥ 3 run và hoàn tác nếu không hiệu quả. -->

| Date | Proposal | File | Change | Evidence | Metric to watch | Baseline | Result after ≥3 runs |
|---|---|---|---|---|---|---|---|
| 2026-12-02 | P-009 | ~/.claude/commands/feature.md (mục 3) | + tiêu chí về lưu / hẹn lại / chờ / nhiều bước phải có tiêu chí đường lỗi | F-013 S6, F-014 S7 | Runs PASS at verify round 1; Avg verify rounds | 1 / 3; 2 | |
| 2026-12-02 | P-010 | ~/.claude/commands/go.md (mục 1, dòng UNTESTABLE) | + orchestrator đọc lại nhánh lỗi của tiêu chí UNTESTABLE trước khi verify | F-013 S6, F-014 S7 | Verifier blockers / step: implementer, orchestrator | 0.21; 0.29 | |
| 2026-12-02 | P-011 | ~/.claude/commands/go.md (mục 2, bước 1) | + cho phép orchestrator tự chạy lệnh kiểm khi output ngắn | F-013 vòng 2-3, F-014 vòng 1-2 | Avg verify rounds không tăng | 2 | |
| 2026-12-02 | P-012 | ~/.claude/commands/feature.md (mục 3, sau dòng Contracts) | + khai tên và chữ ký thành viên công khai mà bước (test) sẽ gọi | F-013 S4/S7, F-014 S3, F-016 S1 | Số dòng Amended contract mỗi run | 2.7 / run | |
