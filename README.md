# 公文编制与排版 · gongwen-docx

一个用于中文公文起草和 Word 排版的 Codex Skill。可以根据材料生成可编辑的 DOCX，也可以只调整已有公文中的指定段落，另存为新文件。

**[下载 v1.0.0 安装包（ZIP）](https://github.com/0xEllison/gongwen-docx/releases/download/v1.0.0/gongwen-docx-v1.0.0.zip)** · [查看版本说明](https://github.com/0xEllison/gongwen-docx/releases/tag/v1.0.0) · [安装方法](#在-codex-中使用)

## 排版效果预览

《关于开展年度档案移交工作的通知》展示了二号加粗主标题、三级标题、正文、落款和版记在一页 A4 纸上的排版效果。

[下载 Word 样稿（DOCX）](examples/年度档案移交通知.docx?raw=true) · [查看高清原图（PNG）](examples/年度档案移交通知.png?raw=true)

<p align="center">
  <a href="examples/年度档案移交通知.png?raw=true">
    <img src="examples/年度档案移交通知.png" width="620" alt="年度档案移交通知整页预览，主标题居中加粗，正文分三级，右下方为落款和日期，页底为版记">
  </a>
</p>

预览图由 LibreOffice 使用替代字体渲染。Word 样稿保留了下方排版规则指定的字体，实际字形和换行可能因设备而异。

## 在 Codex 中使用

解压上方的 ZIP 安装包，将包含 `SKILL.md` 的 `gongwen-docx` 文件夹放入 `~/.codex/skills/`。如果设置了 `CODEX_HOME`，请放入 `$CODEX_HOME/skills/`。安装后，`SKILL.md` 应直接位于 `skills/gongwen-docx/` 下。

也可以通过 Git 安装，获取主分支的最新版本。

```sh
git clone https://github.com/0xEllison/gongwen-docx.git "${CODEX_HOME:-$HOME/.codex}/skills/gongwen-docx"
```

确保运行脚本的 Python 3 环境已安装 `python-docx`，然后在 Codex 新对话中输入需求，例如

> 请用 $gongwen-docx 把所附工作安排写成一份通知，保留原定时间和责任部门，生成可编辑的 Word 文档。

> 请用 $gongwen-docx 给这份公文套排，只改标题、正文和版记的字体、字号及行距，保留原文、编号和页边距。

## 排版规则

| 位置 | 字体 | 字号与字重 |
| --- | --- | --- |
| 主标题 | 方正小标宋_GBK | 二号，22 磅，加粗 |
| 正文 | 仿宋_GB2312 | 三号，16 磅 |
| 一级标题「一、」 | 黑体 | 三号，16 磅 |
| 二级标题「（一）」 | 楷体_GB2312 | 三号，16 磅 |
| 三级标题「1.」 | 仿宋_GB2312 | 三号，16 磅 |
| 版记 | 仿宋_GB2312 | 四号，14 磅 |

默认只加粗公文主标题。给 `new` 或 `format` 加上 `--no-title-bold`，可让新稿使用常规字重，或在套排时保留原有字重。

新稿默认采用 A4 纵向，页边距上 3.7、下 3.5、左 2.8、右 2.6 厘米，行距固定 28 磅。具体单位另有模板时，可在请求中指定。

## 直接运行脚本

将以下内容用 UTF-8 保存为 `文稿.txt`，每行对应一个段落。标题序号写在文字中。

```text
标题|关于核对档案目录的通知
主送|各部门：
正文|请各部门核对本部门的档案目录。
一级|一、核对范围
正文|请逐件核对文件标题、成文日期和页数。
```

从仓库根目录运行

```sh
python3 scripts/gongwen.py new 文稿.txt 通知.docx
```

已有文档的段号映射、局部套排和预览方法见 [SKILL.md](SKILL.md)。脚本不会覆盖同名文件。表格、文本框、域及修订需要按原稿结构另行检查。

仓库不包含字体文件。请使用已获授权的字体。设备缺少指定字族时，Word 或 WPS 可能替换字体，影响换行和分页。
