# Word / Excel Fact Assembly & Attachment Pack

[中文](README.md) · [English](README.en.md) · [Download ZIP](https://github.com/GlennParkerGP831-stack/fact-assembly-attachment-pack/releases/download/v0.1.0/fact-assembly-attachment-pack-v0.1.0.zip) · [Try a sample](#try-a-sample)

**Pack only the attachments you intend to hand over.** Useful for audit evidence, due-diligence supplements and other document handovers. The Agent Skill prepares and checks the manifest. The optional local tool previews the selection and creates an attachment ZIP after confirmation. Share the main document separately.

## Try a sample

1. Open the [Word sample](assets/examples/word/example.docx) or [Excel sample](assets/examples/excel/example.xlsx). The data are synthetic.
2. In Word, find the manifest at the end under **本次打包附件清单**. In Excel, use the visible **打包附件** worksheet. Keep the exact three column names: **编号** (ID), **文件名称** (exact filename), **本次处理** (action).
3. From the repository root, with Python 3.9 or later, run one of these commands. The default is preview only, so it does not write a ZIP:

```sh
python3 -IB tools/pack.py assets/examples/word/example.docx
python3 -IB tools/pack.py assets/examples/excel/example.xlsx
```

Only rows marked **本次打包** are included, in manifest order. **原包已有** (already provided), **仅供对照** (reference only), and **待补** (pending) are excluded. The Word sample selects 27-01, 27-02 and 03; the Excel sample puts 03 first. An old attachment number in a filename is not a new row.

To create a ZIP, review the plan, the selected file versions and the intended recipients. Use the full preview digest below instead of `PREVIEW_DIGEST`; the output path must not already exist.

```sh
python3 -IB tools/pack.py assets/examples/word/example.docx --output sample.zip --confirm PREVIEW_DIGEST
```

## Templates and Skill installation

- [Word template](assets/templates/facts.docx) · [Excel template](assets/templates/facts.xlsx) · [Skill instructions](SKILL.md)
- For a client supporting [Agent Skills](https://agentskills.io/specification), follow its installation instructions. In a Codex project, create `.agents/skills/fact-assembly-attachment-pack/` and copy in `SKILL.md`, `assets/` and `LICENSE`. Verify any existing copy before replacing it. Reopen the conversation and confirm the skill appears. To uninstall, remove the copy you installed.

## Limits

The public tool matches exact filenames in the same folder as the main document. It does not search other folders or drives, use the network or send files. It supports UTF-8 TXT, PDF, JPEG and PNG attachments; 32 MiB per main document or attachment, 128 MiB total attachment size. Keep the manifest as plain text cells with no formulas, merged cells or tracked changes. Review sensitive content and metadata yourself before sharing. Tested on macOS; Windows and other Office/client combinations have not been tested.

MIT license. [License](LICENSE) · [Full Chinese instructions](README.md)
