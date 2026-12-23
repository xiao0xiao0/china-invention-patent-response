# 中国发明专利审查意见答复

`china-invention-patent-response` 帮助申请人和代理人把审查意见拆成可核对的问题，定位原申请记载，并按证据逐点起草答复。适用于第一次及后续审查意见通知书。

## 从哪里开始

准备通知书全文、原始申请文件、引证文件及最新答复稿。明确本次是否允许修改申请文件。收到通知书后，可先只做分析。

```text
请用 $china-invention-patent-response 把通知书中的异议逐项编号。每项列出原申请位置、已有依据、仍缺的证据和答复建议。此次只陈述意见，不修改申请文件。先给问题表。
```

| 任务 | 可参考的内容 |
|---|---|
| 拆解异议、选择答复方式 | [问题矩阵与逐点答复模板](references/response-strategy-and-templates.md) |
| 核对公开日期、证明事项和证据边界 | [证据与补充说明](references/evidence-and-example-boundaries.md) |
| 解释参数选取和计算过程 | [可复算的合成示例](references/worked-example-algorithm-sufficiency.md) |
| 核对答复文档中的占位符、公式和页数 | [Word 交付与分页检查](references/word-delivery-qa.md) |

申请前的选题、权利要求和实施例撰写可使用[中国发明专利撰写与修订](https://github.com/xiao0xiao0/invention-patent-drafting)。

## 安装

在 Windows PowerShell 中执行以下命令，安装后重新打开 Codex 会话。已有同名目录时，先保留自己的修改。

```powershell
git clone https://github.com/xiao0xiao0/china-invention-patent-response.git "$env:USERPROFILE\.codex\skills\china-invention-patent-response"
```

仅整理问题和起草文字时无需启动 Word。处理 DOCX 需配合 `documents:documents`。原生验证依赖 Windows 和 Microsoft Word。处理公式、变量和编号时还需要 MathType 与 [Word 原生公式技能](https://github.com/xiao0xiao0/word-mathtype-native-equations)。

## 只读检查脚本

在仓库根目录使用 Python 3.10 或更高版本运行，无需额外安装 Python 包。

```powershell
python scripts/inspect_response_docx.py --help
python scripts/inspect_response_docx.py "答复稿.docx"
```

若已在 Word 重新分页后确认实际页数，可加 `--actual-pages 13` 比对缓存页数，将 13 换成实际统计值。只有本次明确要求检查最终版式时才渲染页面。

脚本只读取文件。JSON 中的 `equation_dsmt4_markers` 按正文内的 OLE 属性计数，无法验证对象能否打开或编辑。退出码 1 表示发现占位符，2 表示输入或解析失败。即使退出码为 0，也请检查 `warnings` 和文档内容。原生验证、包检查和内容提取分别记录。

## 使用边界

申请文件、客户资料、通知书和证据附件请保存在获授权的项目目录中。脚本输出可能含本地路径或原文片段，分享前先脱敏。合成示例只演示计算过程。答复依据、期限和最终文本请交由专利代理师核实。本工具不提供法律意见或授权保证。

本仓库采用 [MIT 许可证](LICENSE)。第三方软件及外部资料遵循各自许可。
