# 元素法典 · The Code of Quintessence

四份 2022 年的中文《元素法典》DOCX 档案，底本署名**元素法典制作委员会**。文献保存了早期 NovelAI 图像生成社区的试验、编辑与投稿记录。书内记录的模型及提示词属于当时的使用环境。

## 阅读与下载

在 [v2022.11.20-r1](https://github.com/weiserTelysta/the-code-of-quintessence/releases/tag/v2022.11.20-r1) 下载四份原始 DOCX，或下载 `quintessence-zh-cn.zip`，解压后打开其中的 `index.html`。阅读包包含四卷 HTML、可复用的 JSON 和原插图。中文在线版见 [Telysta 元素法典](https://telysta.com/resources/quintessence/)。

- [原件清单与 SHA-256](docs/originals.json)
- [来源、传播和授权记录](docs/provenance.md)
- [转录、校勘、翻译和贡献方式](docs/editorial.md)

## 重建与校勘

仓库外的原件和生成文件位于 `originals/` 与 `local/`。需要 Python 3.11 或更新版本。可将发布资产里的 DOCX 依照 [原件清单](docs/originals.json) 改回中文文件名，放入一个目录，然后运行：

```sh
python3 scripts/archive.py --source "/path/to/originals" --check
```

`local/index.html` 对应本地校勘版，提供底本 Word 批注索引。通过组合卷号与段号可定位原文和补充记录。「星霞海」是 Telysta 的索引用图，独立于四卷原件。发布制品由 `python3 scripts/release.py /path/to/output` 重建，原件和阅读包按 `SHA256SUMS` 校验。
