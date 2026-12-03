# CLAUDE.md テンプレート集（4階層）

| 階層 | 名称 | 実ファイル（これがテンプレート本体） | 配置場所 |
|---|---|---|---|
| 第1層 | 個人版 | `templates/claude-md/個人版.md` | 各自の `~/.claude/CLAUDE.md` |
| 第2層 | 事務所全体版 | `/CLAUDE.md` | リポジトリ直下 |
| 第3層 | 業務特化版（分野別） | `domains/<分野>.md` | `domains/` |
| 第4層 | 業務個別版 | `projects/_template/CLAUDE.md` | `projects/YYYY-NNN_業務名/CLAUDE.md`（`/new-project` で自動生成） |

設計の考え方は `docs/04_CLAUDE.md_4階層設計.md` を参照。
