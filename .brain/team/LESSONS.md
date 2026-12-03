# Lessons & upgrade proposals
<!-- Do /retro quản lý. Bạn chỉ cần đổi Status của đề xuất: PROPOSED → APPROVED hoặc REJECTED, rồi chạy /retro apply. -->

Reviewed runs: F-012, F-013, F-014, F-016

## Lessons
<!-- Mỗi bài học một dòng. Cause: agent-prompt | tagging | spec-quality | project-knowledge | verifier-miss | one-off
     ví dụ: | L-001 | implementer không chạy lint trước khi báo DONE | agent-prompt | implementer | F-012 S1, F-014 S3 | 2 | -->
| ID | Lesson | Cause | Agent / file | Evidence | Count |
|---|---|---|---|---|---|
| L-001 | Spec dời file cấu hình mà chưa kiểm tra code đọc file đó từ đâu (`load_dotenv` tìm `.env` ở gốc) nên phải sửa spec giữa chừng | spec-quality | commands/feature.md | F-012 S3 | 1 |
| L-002 | Bước thuần cơ học có Check rõ (git rm, sửa .gitignore) bị gắn [sonnet]; orchestrator tự làm thay vì giao | tagging | commands/feature.md | F-012 S8 | 1 |
| L-003 | Tách file thành gói con làm test canh dùng `glob("*.py")` mất phạm vi quét mà spec không nêu; verifier bắt được ở mức nit | spec-quality | commands/feature.md | F-012 S6 | 1 |
| L-004 | Sửa file bằng script Python qua heredoc bash làm hỏng chuỗi escape (`\r\n`, `\b`) trên working tree CRLF; đã ghi KNOWLEDGE [edit] | project-knowledge | KNOWLEDGE.md | F-012 S5, F-012 S9 | 1 |
| L-005 | `git add -A` kèm pathspec không tồn tại thất bại im lặng, commit thiếu file phải amend | one-off | orchestrator | F-012 S2 | 1 |
| L-006 | Tiêu chí về lưu / hẹn lại / chờ / luồng nhiều bước chỉ tả đường thành công; đường lỗi (lưu lỗi, hết hạn chờ, ngữ cảnh đổi giữa chừng, một bước lỗi) không có tiêu chí nên thành blocker | spec-quality | commands/feature.md | F-013 S6 (AC7: lưu hẹn lại ghi nhầm chỗ), F-014 S7 (AC8 flush lỗi im lặng; AC11 bỏ bước xóa số) | 2 |
| L-007 | Tiêu chí tester báo UNTESTABLE (luồng UI) đi tiếp không có test và không ai đọc lại nhánh lỗi; cả 4 blocker UI của hai run đều rơi vào đúng các tiêu chí này | spec-quality | commands/go.md | F-013 S6 (AC7), F-014 S7 (AC8, AC11) | 2 |
| L-008 | Spec tả hành vi mà không khai thành viên phải thêm, nên phải Amended contract giữa chừng (HeaderChanged, OnUiThread, UseAutoHeight, DiscardPendingEdits; ForClient, ResumeAutoSave, LongRunningMethods). Quy tắc P-007 trong go.md đã bắt được ở bước DONE — chưa cần đề xuất | spec-quality | commands/feature.md | F-013 S4, S7, vòng kiểm 1; F-014 S3, vòng sửa 1; F-016 S1 (`UiSettings.ClampBoxInfoHeight` phải chốt tên khi giao tester) | 3 |
| L-009 | Test của tester chỉ thử dạng hỏng đơn giản nhất (header hỏng không có body) nên lỗi lệch frame lọt tới verifier | spec-quality | tester | F-014 S2 | 1 |
| L-010 | Implementer thêm `return` sớm làm bỏ bước sau, đổi hành vi gốc mà spec không khai báo | one-off | implementer | F-014 S7 | 1 |
| L-011 | Subagent chạy `python -` kèm heredoc rỗng để lại shell nền treo dù prompt đã cấm; đã ghi KNOWLEDGE [env] | project-knowledge | KNOWLEDGE.md | F-014 S5, S7 | 1 |
| L-012 | Orchestrator tự chạy lệnh kiểm (pytest -q, dotnet test) thay vì gọi runner vì output chỉ vài dòng; quy trình ghi bắt buộc runner | tagging | commands/go.md | F-013 vòng kiểm 2-3, F-014 vòng kiểm 1-2 | 2 |
| L-013 | Bước viết lại xuyên ba tầng (đường ghi số lượng) gắn [sonnet] rồi orchestrator phải tự làm; thứ tự bước xóa code chết đặt sau bước viết lại | tagging | commands/feature.md | F-014 S6, S8 | 1 |
| L-014 | Test layout so `PointToScreen` trên form chưa Show: control lồng trong SplitContainer trả tọa độ sai, implementer báo fail do test; đã ghi KNOWLEDGE [test-cs] | project-knowledge | KNOWLEDGE.md | F-016 S1/S3 | 1 |
| L-015 | Việc bố cục UI chỉ có tiêu chí hình học (số cột, chiều cao tối thiểu); lỗi nhìn thấy được (ô số dính size kế bên, "XXXL" bị cắt) chỉ lộ khi orchestrator xem ảnh render. Ảnh render lúc viết spec cũng là thứ tìm ra lỗi gốc (lưới size 0 px) | spec-quality | commands/feature.md | F-016 S4 | 1 |
| L-016 | Implementer nhận biết "người dùng kéo splitter" bằng `MouseButtons` lúc `SplitterMoved` (chuột đã nhả); tiêu chí AC5 bị tester báo UNTESTABLE, orchestrator bắt được khi đọc lại nhánh theo P-010 — bằng chứng đầu tiên P-010 có tác dụng | one-off | implementer | F-016 S3 | 1 |
| L-017 | Spec liệt kê test cũ cần đổi nhưng sót một test viết cứng hành vi cũ (5 cột); tester tự đổi đúng nhưng ngoài danh sách | spec-quality | commands/feature.md | F-016 S1 | 1 |

## Proposals
<!-- ví dụ:
### P-001 implementer chạy lint trước khi báo DONE
Status: PROPOSED
From: L-001
Target: .claude/agents/implementer.md → ## Learned rules
Change: + "Before reporting DONE, run the project's Lint command on the files you changed and fix what it reports."
Expected: giảm blocker loại lint ở vòng verify 1
Watch: SCORECARD implementer "Blockers / step" (baseline 0.6)
-->

### P-009 Tiêu chí về lưu / chờ / nhiều bước phải có đường lỗi
Status: APPLIED (2026-12-02)
From: L-006
Target: ~/.claude/commands/feature.md → mục 3 "Write the spec" (file global, ảnh hưởng mọi repo)
Change: + "- An acceptance criterion about saving, retrying, waiting or a multi-step flow gets a sibling criterion for its failure path: what the user sees and what state is left when the step fails, times out, or the context changes meanwhile; and whether later steps still run. (P-009)"
Expected: bớt blocker loại "đường lỗi im lặng" ở vòng verify 1
Watch: SCORECARD "Runs PASS at verify round 1" (baseline 1 / 3) và "Avg verify rounds" (baseline 2)

### P-010 Tiêu chí UNTESTABLE phải được đọc lại nhánh lỗi trước khi gọi verifier
Status: APPLIED (2026-12-02)
From: L-007
Target: ~/.claude/commands/go.md → mục 1, dòng `UNTESTABLE` (file global, ảnh hưởng mọi repo)
Change: thay "note it in the spec's Verification section as a manual check and continue." bằng "note it in the spec's Verification section as a manual check and continue; before "2. Verify", read the code path of each UNTESTABLE criterion yourself and trace its failure branches (error, timeout, cancel, early return) against the criterion. (P-010)"
Expected: blocker ở tiêu chí không có test được bắt trước vòng verify
Watch: SCORECARD "Verifier blockers" của implementer (baseline 0.21 / step) và orchestrator (baseline 0.29 / step)

### P-011 Cho phép bỏ runner khi output lệnh kiểm ngắn
Status: APPLIED (2026-12-02)
From: L-012
Target: ~/.claude/commands/go.md → mục 2 "Verify", bước 1 (file global, ảnh hưởng mọi repo)
Change: + sau câu đầu: "When every Verification command prints a short summary (quiet test runs, a build tail), you may run them yourself and write `orchestrator ran directly` in the Runner column. (P-011)"
Expected: quy trình khớp thực tế, bớt một lượt agent mỗi vòng kiểm
Watch: SCORECARD "Avg verify rounds" không tăng (baseline 2)

### P-012 Spec khai tên và chữ ký thành viên công khai mà test sẽ gọi
Status: APPLIED (2026-12-02)
From: L-008
Target: ~/.claude/commands/feature.md → mục 3, sau dòng "- **Contracts**: …" (file global, ảnh hưởng mọi repo)
Change: + "  Name every new public member a `(test)` step must call — property, method with its signature, test seam — not only the behaviour, so tests and code agree without a mid-run amendment. (P-012)"
Expected: bớt "Amended" contract giữa lúc chạy (F-013: 4, F-014: 3, F-016: 1)
Watch: số dòng "Amended" trong spec / Step log mỗi run (ghi ở cột Notes của SCORECARD History); baseline 2.7 / run
