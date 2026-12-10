# software-copyright

面向中文计算机软件著作权登记的通用 Agent Skill，适用于 Web、桌面端、移动端、命令行工具及服务端软件。依据目标项目实际源码与运行事实，自动整理并核验**用户手册、技术说明、申报资料及源程序交存文档**（DOCX / PDF）。

## 核心特性

- **基于项目事实，不虚构功能**：每次任务重新读取目标仓库的依赖配置、入口、核心模块与数据存储，建立“功能—源码位置—操作证据”映射，不将计划功能写成已实现功能。
- **前置确认门禁**：生成正式文档前一次性向用户确认软件全称、版本号、著作权人、完成/发表日期、硬件环境口径、截图方式及最终交付清单，减少返工。
- **草稿区与正式交付目录严格隔离**：中间脚本、源文件清单、原始截图与核验日志保存在临时/草稿目录；用户指定的交付目录只保留最终干净文件，修改时直接覆盖，不生成带多余后缀的副本。
- **去 AI 味、段落化用户手册**：禁止用项目符号和表单式小标题机械堆砌，要求使用面向审核员与普通用户的自然段落描述可见控件、操作流程、异常提示与系统反馈，杜绝空泛口号与解释写作方式的元话语。
- **对齐中国版权保护中心网报字段**：按线上申请表顺序输出申报信息，并显式列出**源程序量（代码行数）**的物理行总数、非空行总数、统计范围及空白行/注释处理口径，确保跨文档数字完全一致。
- **真实截图与脱敏原则**：支持在隔离样例环境中采集真实界面截图，不改动生产数据，不暴露明文密码与令牌，未采集流程绝不伪造或拼接截图。
- **源码固定分页与 PDF 实测核验**：内置 `scripts/source_document.py`，按每页 50 条非空源码行分页（不足 60 页全量交存，超过 60 页取前 30 页 + 后 30 页），保留全部注释与字符串，默认每行带 5 位连续行号、按 95 列真实显示折行并自适应精确固定行距铺满 A4 版面（避免页底大段空白），并结合本机 Word / WPS 与 PyMuPDF 实测 PDF 页数、字体嵌入与首尾页连续性。

## 目录结构

```text
software-copyright/
├── SKILL.md                    # Agent Skill 主指令与全流程规范
├── README.md                   # 项目说明文档
├── .gitignore
└── scripts/
    ├── source_document.py      # 通用源程序固定分页 DOCX 与 SHA-256 清单生成脚本
    └── fix_rz_tool.py          # 可选兼容脚本（仅在审查第三方 rz_code 工具补页缺陷时使用）
```

## 安装方法

将本仓库克隆到你的 Coding Agent 对应的 Skills 目录中即可自动加载：

```bash
# 示例：全局 Skills 目录（按所用 Agent 实际路径调整）
git clone https://github.com/Zylvia-lin/software-copyright.git ~/.gemini/config/skills/software-copyright
```

或在 Windows PowerShell 中：

```powershell
git clone https://github.com/Zylvia-lin/software-copyright.git "$HOME\.gemini\config\skills\software-copyright"
```

## 环境要求

- **Python 3.10+** 与 `python-docx`（用于生成可编辑 DOCX 及源程序文档）：
  ```bash
  pip install python-docx
  ```
- **PDF 导出与页数/字体核验（推荐）**：
  - Windows 环境可使用本机 Microsoft Word 或 WPS Office（配合 `pywin32` COM 调用）导出 PDF；
  - 安装 `PyMuPDF`（`fitz`）自动核验真实 PDF 页数、字体嵌入与图片数量：
    ```bash
    pip install pywin32 pymupdf
    ```
- 文档默认统一使用系统已安装的 **微软雅黑** 或 **宋体**（同步设置 `ascii`、`hAnsi`、`eastAsia`、`cs` 全部字体槽位并清除主题字体覆盖），避免跨环境转换缺字或字体替换。

## 使用方式

### 1. 在 Coding Agent 中直接调用

打开目标软件项目后，直接向 Agent 发出类似指令：

> 帮我使用 `software-copyright` 整理软件著作权材料，输出到 `docs/copyright` 目录。

Agent 会按 `SKILL.md` 流程完成：信息确认 → 源码与功能核查 → 隔离环境截图 → 生成源程序/用户手册/技术说明/申报资料 → 导出 PDF 并实测核验页数与字体。

### 2. 单独运行源程序分页脚本

```bash
python scripts/source_document.py \
  --project /path/to/your-project \
  --files /path/to/source_files.json \
  --output /path/to/output/源程序.docx \
  --title "软件全称 V1.0.0"
```

常用参数说明：

| 参数 | 必填 | 默认值 | 说明 |
| --- | --- | --- | --- |
| `--project` | 是 | — | 目标软件项目根目录 |
| `--files` | 是 | — | 按交存顺序排列的相对路径 JSON 数组 |
| `--output` | 是 | — | 输出 DOCX 文件路径（同目录自动生成 `.manifest.json`） |
| `--title` | 是 | — | 页眉显示的软件全称与版本号 |
| `--columns` | 否 | `95` | 单行显示列宽（全角字符按 2 列计算，制表符按 4 空格展开） |
| `--no-line-numbers` | 否 | 关闭（默认输出行号） | 传入后隐藏每行前的 5 位全局非空行号 |

## 免责声明

本工具仅用于辅助整理与核验软件著作权登记所需的文档材料，不代为向版权登记机构提交申请、签署法律文件或保证登记结果。正式提交前请由申请人核对所有权利人信息、日期、实测环境及开源许可一致性。
