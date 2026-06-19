# 看拼音写词语 · Claude Code Skill

一个 [Claude Code](https://claude.com/claude-code) Skill：把一组中文词语自动做成 **A4 大小、可打印的「看拼音写词语」练习卷**。

- 每个词 **拼音在上、田字格在下**，拼音逐字居中对齐在对应田字格正上方
- 田字格为规范样式：**红色实线外框 + 浅红虚线十字**
- 按 **字数自动分组**（两字词在前、三字、四字依次往后），并按词长选择每行词数，**省纸**
- 输出 `.docx`，用 Word / WPS 打开即可打印

适合中小学语文（尤其小学）生字词的听写、抄写、默写练习。

## 效果预览

![看拼音写词语练习卷示例](docs/preview.png)

## 工作原理

Skill 由两部分组成：

1. **拼音标注**（由 Claude 完成）：读取你给的词语，逐字标注带声调的汉语拼音，处理多音字、轻声、`ü` 等。
2. **排版渲染**（`scripts/generate.js`）：读入一个词语 JSON，生成 A4 Word 文档。脚本本身不依赖联网，纯本地渲染。

## 安装

复制到 Claude Code 的用户 skills 目录即可：

```bash
git clone https://github.com/<your-name>/kan-pinyin-xie-ci.git
cp -r kan-pinyin-xie-ci ~/.claude/skills/kan-pinyin-xie-ci
```

> 注意：安装目录名需为 `kan-pinyin-xie-ci`，与 `SKILL.md` 里的 `name` 一致。

依赖：

- [Node.js](https://nodejs.org/)
- [`docx`](https://www.npmjs.com/package/docx) npm 包：`npm install -g docx`

## 使用

装好后，在 Claude Code 里直接说：

> 散落、闲散、窃窃私语、奇形怪状……做成看拼音写词语

Claude 会自动标注拼音、分组、生成 `.docx`。

### 手动运行（不通过 Claude）

也可以直接调脚本。先准备一个输入 JSON（见 [`example_input.json`](example_input.json)）：

```json
{
  "title": "看拼音，写词语",
  "show_name_line": true,
  "words": [
    { "hanzi": "散落", "pinyin": ["sàn", "luò"] },
    { "hanzi": "窃窃私语", "pinyin": ["qiè", "qiè", "sī", "yǔ"] }
  ]
}
```

然后运行：

```bash
node scripts/generate.js example_input.json 看拼音写词语.docx
```

- `pinyin` 是逐字音节数组（**必填**）；田字格个数 = 音节个数。
- 轻声用不带调号的元音，如 `葫芦 -> ["hú", "lu"]`。
- 词语不用自己排序，脚本会按字数分组。

### 可调项（可选）

在 JSON 里加 `layout`：

```json
"layout": {
  "box": 760,
  "max_box_cols": 10,
  "per_row": { "2": 5, "3": 3, "4": 2 }
}
```

- `box`：田字格边长（DXA，1440 = 1 英寸）。
- `per_row`：按词长覆盖每行词数。
- `max_box_cols`：整体密度（每行词数 ≈ `floor(max_box_cols / 词长)`）。

## 许可

MIT，见 [LICENSE](LICENSE)。
