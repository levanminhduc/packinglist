# Lessons & upgrade proposals
<!-- Do /retro quản lý. Bạn chỉ cần đổi Status của đề xuất: PROPOSED → APPROVED hoặc REJECTED, rồi chạy /retro apply. -->

Reviewed runs: F-012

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
