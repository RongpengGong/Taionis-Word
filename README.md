<p align="center"><img src="assets/taionis-logo.png" alt="Taionis 太元" width="100"></p>
<h1 align="center">Taionis Word · 太元智能排版</h1>
<p align="center"><strong>给一份 Word 范文，提取可复用的样式，再套用到另一份稿件。</strong></p>
<p align="center"><b>中文</b> · <a href="README.en.md">English</a></p>

Taionis Word 是一个面向科研写作的智能体技能。它识别标题、正文、图表题和参考文献，把常用格式保存为 JSON 模板，并为稿件生成带原生段落样式的可编辑 DOCX 副本。只给一份范文也能提取模板。

![示例稿件在套版前后的页面对比](docs/before-after.png)

*图中数据为演示用模拟记录。页面由 LibreOffice 渲染，最终分页请在 Word 或 WPS 中复核。*

## 安装

需要 Python 3.9 或更高版本。下载 [ZIP](https://github.com/RongpengGong/Taionis-Word/archive/refs/heads/main.zip) 并解压，或用 Git 克隆仓库。在解压后的项目目录运行对应命令。

| 环境 | 安装到 Codex | 包含页面预览依赖 |
|---|---|---|
| macOS | `python3 install.py` | `python3 install.py --preview` |
| Windows | `py -3 install.py` | `py -3 install.py --preview` |

安装脚本检查 lxml 并复制技能，遇到已有技能目录会停止。安装到 Claude Code 或 DeepSeek Harness 时，在 `install.py` 后面加 `claude` 或 `dsh`。可选页面预览还需要单独安装 [LibreOffice](https://www.libreoffice.org/download/download-libreoffice/)。模板提取、排版和段落回放不需要 LibreOffice。

## 从一份范文开始

安装后新开一个 Codex 对话，附上已排版的 `.docx` 或有示例内容的 `.dotx`，然后输入

> 使用 $taionis-word，提取这份范文的格式，给我可复用的 JSON 模板和一个能调整字号、行距的模板编辑页。

![本地模板编辑器](docs/template-editor.png)

编辑器会显示代表段落编号和匹配数量。例如 4 段正文中有 3 段的格式一致，默认就用这 3 段的格式。你也可以指定另一段作为样板。编辑完成后点击「导出模板」，即可把新模板用于其他稿件。

## 把格式套到新稿件

附上范文或保存过的模板，再附上稿件，说明哪个文件提供格式。

> 使用 $taionis-word，按范文格式排版我的稿件，保留原稿页边距，只处理数据表内的文字，跳过封面信息表。完成后用 WPS 打开副本。

> 使用 $taionis-word，按这个模板排版论文，开启多光标实时展示，最后给我页面对比和未处理段落清单。

![按段落回放套版过程](docs/review.png)

多光标在独立的本地浏览器页面显示。完成后可点选段落核对前后参数。原文件保持不变，结果保存在新目录的 `formatted.docx`，不使用 Word 的修订模式。

## 兼容性与边界

- macOS 版 Microsoft Word 和 WPS 已用样稿测试打开。Windows 使用同一套 DOCX 处理代码，软件启动逻辑已做模拟测试，尚未在 Windows 真机验证。
- 可提取常用中西文字体、字号、字重、对齐、行距、缩进、段前段后间距、纸张大小和页边距。保留稿件的页眉页脚、表格边框、列宽和编号体系。复杂封面和浮动对象需要人工复核。
- 含引用域、修订、内容控件的段落默认跳过。图像、公式和其他嵌入内容保留在稿件中。生成后会重新读取文件，检查内容和格式差异。
- 本地脚本无需额外 API 密钥。JSON 模板不含段落摘录。扫描结果、计划、报告和页面预览可能含有原文，分享前请检查。使用联网智能体时，文档处理还受所选智能体的数据设置影响。

## 本地试跑

在项目根目录运行以下命令即可生成模拟范文和稿件。Windows 用户可将 `python3` 换为 `py -3`。每次试跑使用新的输出目录。

```bash
python3 -m pip install -r requirements.txt python-docx
python3 tests/samples.py demo
python3 scripts/word_session.py extract --input demo/reference.docx --out demo/template.json --editor demo/editor.html
python3 scripts/word_session.py plan --input demo/draft.docx --template demo/template.json --session demo/job --tables
python3 scripts/word_session.py apply --session demo/job
python3 scripts/word_session.py check --session demo/job
```

[技能使用说明](SKILL.md) · [格式参数与段落角色](references/format.md) · [Taionis image-AI](https://github.com/RongpengGong/Taionis-image-AI) · [Taionis image-PPT](https://github.com/RongpengGong/Taionis-image-PPT)
