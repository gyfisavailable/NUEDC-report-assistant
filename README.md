# NUEDC 报告撰写助手

一个基于 Python、Tkinter 和 `python-docx` 的本地报告结构生成工具，面向全国大学生电子设计竞赛（NUEDC）报告撰写。它用可视化方式编辑报告标题树和正文，把内容写入指定的 Word 模板，并自动处理标题编号、图注、表注和分页。

## 下载

- 最新版本与更新记录：[Releases](https://github.com/gyfisavailable/NUEDC-report-assistant/releases/latest)
- 直接下载 v1.0.0 发布包：[NUEDC-report-assistant-1.0.0.zip](https://github.com/gyfisavailable/NUEDC-report-assistant/releases/download/v1.0.0/NUEDC-report-assistant-1.0.0.zip)

也可以直接克隆仓库使用：

```bash
git clone https://github.com/gyfisavailable/NUEDC-report-assistant.git
```

## 功能

- 可视化编辑一级、二级、三级标题，支持套用默认模板。
- 可在标题下填写正文，正文支持：
  - `《图注文字》`：插入图片占位符和对应图注。
  - `[表格标题,行数,列数]`：插入三线表和表注。
- 支持摘要和关键词。
- 支持从已有报告读取标题结构和正文，再继续修改。
- 可选择在已有文档上增量修改，或从模板重新生成。
- 自动编号标题、图注和表注。
- 命令行模式支持读取 JSON 配置批量生成。

## 环境要求

- Python 3.9 或更高版本（已在 Python 3.13 上验证）。
- Windows 10/11 可直接使用 Tkinter；Linux 需要额外安装 `python3-tk`。
- 依赖包见 `requirements.txt`。

安装依赖：

```bash
python -m pip install -r requirements.txt
```

## 启动

### Windows 图形界面

双击 `NUEDC_tool.bat`，或运行：

```bash
python NUEDC_gui.py
```

首次运行前请先执行上面的依赖安装命令。

### 命令行

使用示例配置生成一份演示报告：

```bash
python NUEDC_tool.py --config examples/example_config.json
```

也可以指定输出目录和模板：

```bash
python NUEDC_tool.py --config examples/example_config.json --output-dir D:\reports --template templates\电赛报告模板.docx
```

没有 `--config` 时会进入交互式命令行。

## 目录结构

```text
.
├── NUEDC_gui.py                # Tkinter 图形界面
├── NUEDC_tool.py               # 命令行与 Word 生成逻辑
├── report_paths.py             # 默认路径与文件名处理
├── NUEDC_tool.bat              # Windows 启动脚本
├── LICENSE                     # MIT License
├── requirements.txt
├── templates/
│   └── 电赛报告模板.docx
├── reports/
│   └── .gitkeep                # 生成的报告默认放在这里
└── examples/
    └── example_config.json
```

## 输出位置

默认输出到：

```text
reports/<题号>/<题号>报告.docx
```

也可以在界面里填写“另存为文件名”，或通过环境变量 `NUEDC_REPORT_DIR` 指定报告根目录。

## 模板说明

默认模板是 `templates/电赛报告模板.docx`。工具依赖模板中的以下约定：

- 主标题段落样式、一级/二级/三级标题样式、正文样式和图表题注样式。
- 文档中存在一级标题“参考文献”，新增内容会插入到它之前。
- 正文中可继续使用 `《图注文字》` 和 `[表格标题,行数,列数]` 标记。

如果替换模板，请保留对应的 Word 样式和“参考文献”标题。也可以通过 `--template` 或环境变量 `NUEDC_REPORT_TEMPLATE` 指定其他模板文件。

## 环境变量

| 变量 | 作用 |
| --- | --- |
| `NUEDC_REPORT_DIR` | 报告输出根目录 |
| `NUEDC_REPORT_TEMPLATE` | 报告模板 `.docx` 路径 |
| `NUEDC_CONFIG_DIR` | 本地配置目录，默认为系统用户配置目录下的 `NUEDCReportAssistant` |

## 配置文件与隐私

- 界面最近一次填写的配置保存在系统用户配置目录，不在仓库目录内。
- `reports/` 下生成的报告已被 `.gitignore` 忽略。
- 工具本身不发起网络请求。
- 发布或提交前，请检查模板和示例内容是否包含需要保密的个人信息。

## 许可证

本项目基于 [MIT License](LICENSE) 开源。
