# Resume Maintenance · 简历维护 Skill

**用一份经过核实的经历，写出针对不同岗位的中英文简历。**

[Codex Skill](SKILL.md) 根据岗位描述选项目、追问缺失的证据、把新事实写回私有母版。[本地脚本](scripts/resume.py) 把确认过的内容排成可编辑的 Word 和单页 PDF，检查目标岗位、正文一致性和字体嵌入。已有文案时也可以单独使用脚本，无需 API Key。

| 中文 · [查看输入](examples/zh.json) | English · [View input](examples/en.json) |
| :---: | :---: |
| [![中文版示例，图书馆座位预约研究](examples/zh.png)](examples/zh.png) | [![English sample with a library booking study](examples/en.png)](examples/en.png) |

两张预览由仓库内的示例直接生成。人物、机构、项目和测试数据均为虚构。点击图片可查看大图。

## 用 Codex 从岗位描述开始

把本仓库放进一个**私有求职工作区**。在该工作区根目录执行以下命令，将整个项目作为一个 [Codex Skill](https://developers.openai.com/codex/skills/) 使用。

```sh
mkdir -p .agents/skills
git clone https://github.com/Eluneeeeee/resume-maintenance.git .agents/skills/resume-maintenance
```

在 Codex 中打开该工作区，提供目标岗位描述和你愿意分享的经历。可以直接复制这段话。

> $resume-maintenance 请根据我提供的用户研究实习生 JD，找出三项核心工作，逐项匹配已有项目。先查我提供的报告，再问我最多三个会影响简历表述的问题。区分团队交付与个人贡献。将已确认的内容写入私有母版，生成一份中文单页稿，保留内部问题，不要上传或投递。

如果环境不支持自动发现 Skill，也可以让助手直接阅读 [SKILL.md](SKILL.md)。只做分析和访谈时无需安装排版依赖。需要生成文件时，进入 Skill 目录，按下方步骤准备环境。

### 一次访谈如何改变简历

以示例中的图书馆项目为例，岗位要求是能独立设计可用性测试，并根据结果改进原型。

| 步骤 | 内容 |
| --- | --- |
| 原始描述 | 参与图书馆预约系统优化，提升了用户体验。 |
| 主动追问 | 在哪一步出错？你改了什么？复测用的还是同一批人吗？ |
| 核实后 | 首轮 6 名新读者中有 4 人误把选座当作预约成功。我将确认按钮固定到底部，选座后显示“待确认”。另邀 6 人复测新版原型，其中 5 人独立完成预约。 |

两次测试的参与者和观察指标不同。保留两组原始结果，避免据此计算线上转化率。下次针对交互设计岗，可以优先解释状态反馈和按钮位置的取舍。

## 在本地生成 Word 和 PDF

直接使用命令行时，在任意合适的目录克隆仓库。已按上面方式下载的用户只需进入 `.agents/skills/resume-maintenance`。

```sh
git clone https://github.com/Eluneeeeee/resume-maintenance.git
cd resume-maintenance
```

需要 Python 3.10+、[LibreOffice Writer](https://www.libreoffice.org/download/download-libreoffice/) 和 [Poppler](https://poppler.freedesktop.org/)。确保 `soffice`、`pdfinfo`、`pdftotext`、`pdffonts` 和预览所需的 `pdftoppm` 在 PATH 中。示例字体为 Noto Sans CJK SC 和 Liberation Sans。字体替换会改变换行。

<details>
<summary>系统依赖安装示例 · Ubuntu / macOS</summary>

Ubuntu 或采用 Ubuntu 的 WSL 环境

```sh
sudo apt install python3-venv libreoffice-writer poppler-utils fonts-noto-cjk fonts-liberation2
```

macOS 如已使用 Homebrew，可执行以下命令，并通过字体册安装缺少的字体。

```sh
brew install --cask libreoffice
brew install poppler
export PATH="/Applications/LibreOffice.app/Contents/MacOS:$PATH"
```

</details>

在仓库根目录创建 Python 环境，并用虚构示例试跑。

```sh
python3 -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt

python scripts/resume.py build examples/zh.json -o out/zh.docx --role '用户研究实习生' --proof
python scripts/resume.py build examples/en.json -o out/en.docx --role 'UX Research Intern' --proof
```

每条命令生成同名的 `.docx` 和 `.pdf`。`--proof` 额外生成 `-color.png` 与 `-mono.png`，供屏幕和黑白打印预览。脚本从空白 Word 文档排版，无需提供原始模板。目标文件已存在时会停止，请为下一次试跑选择新目录。

### 换成自己的经历

复制一份 [zh.json](examples/zh.json) 或 [en.json](examples/en.json) 到仓库外的私有目录，替换全部虚构内容。每个文件对应一个岗位和一种语言。脚本不会自动翻译、联网检索或推断个人经历。

| 字段 | 内容 |
| --- | --- |
| `language` | `zh` 或 `en`，控制默认栏目名和版式 |
| `name`、`headline`、`contact`、`summary` | 姓名、含岗位名的求职意向、联系方式、一句话优势 |
| `education` | 每行依次为学校与学位、专业、日期 |
| `projects` | 每项依次为项目名、职责、日期、要点列表。每条要点包含小标题和正文 |
| `internship` | 一段实习，结构同单个项目。没有实习时可省略 |
| `skills` | 每行包含技能类别和简短说明 |
| `sections` | 可选，按教育、项目、实习、技能的顺序自定义四个栏目名 |

从原始 JD 单独提取岗位名传给 `--role`。它只匹配求职意向行中的文字。`--expect` 可重复使用，适合核对特定城市、项目或其他必须出现的信息。修改 Word 后，请重新导出同名 PDF 并再次检查。

```sh
python scripts/resume.py check out/zh.docx --role '用户研究实习生' --expect '图书馆座位预约'
python scripts/resume.py check out/en.docx --role 'UX Research Intern' --expect 'Library Seat Booking'
```

成功时显示 `OK`。若报错，先核对以下几项。

- **超过一页**　检查字体是否正确，精简重复技能或低相关项目，再生成新稿。
- **正文不一致**　检查两个文件是否属于同一语言和岗位。脚本按正文顺序比较文字，忽略空白和部分 Unicode 表示差异。第三方模板的多栏阅读顺序可能不适用。
- **内部备注或修订**　移除待核事项、批注和修订，保留一份私有访谈记录。

## 隐私与维护

本地命令只处理指定的文件。使用 AI 助手时，材料如何传输和保留取决于所选服务。真实母版、聊天、求职附件和账号信息应保存在私有目录。不要直接把个人内容写回已跟踪的示例文件。

程序能发现部分内部标记、错配和排版错误。经历真实性、个人分工、视觉效果、文件名及投递对象仍需人工复核。在线主页同步与投递需要另外的授权和对应服务，本项目不含后台任务。

运行测试需要上述系统依赖。测试使用临时目录和虚构样本。

```sh
python -m unittest discover -s tests -v
```

[MIT License](LICENSE) · 本项目的代码和文档采用 MIT 许可证，外部软件与字体沿用各自的许可证。
