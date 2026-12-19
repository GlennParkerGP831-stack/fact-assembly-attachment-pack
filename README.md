# Word／Excel 事实整理与附件打包

[中文](README.md) · [English](README.en.md) · [下载 ZIP](https://github.com/GlennParkerGP831-stack/fact-assembly-attachment-pack/releases/download/v0.1.0/fact-assembly-attachment-pack-v0.1.0.zip) · [试跑一个例子](#先试一个例子)

**按清单打包这次要交的附件：旧材料不重发，缺件不出包。** 面向审计底稿、尽调补件和其他多附件交接。无需安装即可打开模板与虚构示例；运行本地打包工具需要 Python 3.9+。

```mermaid
flowchart LR
  A["Word / Excel"] --> B["列明编号、文件名和处理状态"]
  B --> C["只选本次打包"]
  C --> D{"预览并核对"}
  D -->|"确认且齐全"| E["生成附件 ZIP，主件另附"]
  D -->|"缺件或版本不明"| F["停止并核对"]
```

版本 0.1.0。用一份清单说明这次要交哪些文件。正文可以多次引用同一份证据，清单只为每个文件保留一行。适用于新编的事实整理材料与多附件交接。

## 先试一个例子

打开 [Word 示例](assets/examples/word/example.docx) 或 [Excel 示例](assets/examples/excel/example.xlsx)。数据均为虚构。Word 先列 27-01、27-02，再列 03。Excel 先列 03。结果都应只有三件。文件名中的旧编号不产生新条目。

使用 [Word 模板](assets/templates/facts.docx) 时，在文末“本次打包附件清单”表头下新增行。使用 [Excel 模板](assets/templates/facts.xlsx) 时，直接填“打包附件”工作表。保留首行的编号、文件名称、本次处理三列。编号用文本保存，文件名含后缀和版本。只收“本次打包”。“原包已有”“仅供对照”“待补”都排除。有疑问先停，见 [具体规则](SKILL.md)。

## 安装和卸载 Skill

可先阅读模板，无须安装。使用支持 [Agent Skills](https://agentskills.io/specification) 的客户端时，按客户端说明放入技能目录。以 [Codex 项目级目录](https://developers.openai.com/codex/skills/) 为例，在选定项目的 `.agents/skills/` 中新建 `fact-assembly-attachment-pack`，仅复制本仓库的 `SKILL.md`、`assets/` 和 `LICENSE`。已有同名目录时先核对，避免覆盖。重新打开会话，确认技能列表中出现对应名称。

试用时可说“用 $fact-assembly-attachment-pack 将这组虚构交接记录整理成 Word，逐行核对附件，只预览”。卸载时将自己新增的同名目录移出技能目录，重新打开会话。个人文档另存，不放在技能目录里。

## 可选本地工具

工具独立于 Skill。使用 Python 3.9 或更高版本和支持无链接读取、硬链接的本地文件系统。编号、文件名称、处理状态均须按文本保存。请在仓库根目录运行下列命令，默认仅在内存预览。仅对自己信任且获准读取的静止目录使用。不要向共享日志粘贴文件名或摘要。

```sh
python3 -IB tools/pack.py assets/examples/word/example.docx
python3 -IB tools/pack.py assets/examples/excel/example.xlsx
python3 -IB tests/test_pack.py
```

核对选中项、排除项、摘要及收件权限后，把最后一个参数换为本次预览的 64 位摘要。输出文件必须尚不存在。主件或选入文件改变时重新预览。

```sh
python3 -IB tools/pack.py assets/examples/word/example.docx --output sample.zip --confirm PREVIEW_DIGEST
```

工具只在主件同层匹配全名，只打包 TXT（UTF-8）、PDF、JPEG、PNG。主件与单附件各限 32 MiB，附件总计至多 128 MiB。仅支持普通三列清单，不支持合并、修订、公式或复杂控件。不会联网、扫描子目录或发送文件。工具无常驻组件，停用时移走工具目录即可。

## 边界和验证

在 macOS 上用合成材料测试两种主件、清单顺序、阻断与压缩回读。Windows、其他客户端的技能发现、不同 Office 版本保存后的兼容性未实测。工具会提示部分敏感文件名，不能判断内容保密性，不能替代文档检查或脱敏。PDF 元数据、图片定位、原件内嵌路径及接收权限需另行核查。请勿在公开问题中提交真实文件、个人信息、日志或凭据。

## 许可和依赖

本仓库的原创说明、脚本、空白模板及虚构示例采用 [MIT](LICENSE)。仅处理有权使用的材料。该许可不授予对使用者文件或第三方材料的权利。运行工具及测试仅需 Python 标准库。生成模板所用编辑库、字体、办公软件和客户端均未分发，遵循各自许可。
