# 元素法典 · The Code of Quintessence

四份 2022 年的中文《元素法典》DOCX 本地档案。书中署名为**元素法典制作委员会**。本项目保存的是早期 NovelAI 图像生成社区的编辑、试验和投稿记录。书内所记的模型及提示词是当年的文献内容。

## 在 macOS、Linux 或 WSL 上打开

需要 Git 和 Python 3.11 或更新版本。把四份 DOCX 用原文件名放入 `originals/`，或首次从一个目录接收副本。原件及生成内容均在 Git 排除名单内。以下命令在仓库根目录运行。

```sh
python3 scripts/archive.py --source "/path/to/ysfd" --check
```

打开 `local/index.html`，可逐卷阅读、用浏览器查找正文，或从目录定位段落。无需服务器、JavaScript 或网络。生成的 `volume-*.json` 保留有序的文本、图片、批注及段号。原件和生成目录仅供本地校勘。换机时使用加密备份另行传输原件，用同一条命令对照清单。「星霞海」PNG 是 Telysta 提供的展示插画，独立于四卷原件。见 [视觉来源](docs/provenance.md#telysta-展示插画)。

- [来源、传播和授权状态](docs/provenance.md)
- [原件清单与 SHA-256](docs/originals.json)
- [转录、校勘、翻译和贡献方式](docs/editorial.md)
