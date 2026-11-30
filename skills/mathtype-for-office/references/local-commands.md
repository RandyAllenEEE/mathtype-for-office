## Local tasks supplied with the skill

Use `scripts/invoke-office-task.ps1` from this skill's actual installation for `inspect-word-numbering`, `scan-visio` and `repair-visio`. The wrapper finds the packaged Python/PowerShell runtime relative to the installed skill; it does not require a source checkout. Read the matching reference for inputs and JSON results. These tasks share execution protection with MCP and add no MCP tools. Keep the existing render/update/validate/preview/review MCP workflow for those operations.


1.8.0 接入说明：这三个本地任务现在也提供同实现的 MCP 工具。优先使用 `inspect_mathtype_word_numbering`、`scan_mathtype_visio_equations`、`repair_mathtype_visio_drawing`；下列 CLI 保留兼容。历史上“本地任务不新增 MCP”的限定仅适用于 1.7.0。专项 skill 使用 CLI 回退时，`$skillDirectory` 指向同插件的 `mathtype-for-office` 目录。

<!-- Original local-task section and the 1.8.0 transport compatibility appendix are retained in full. -->
