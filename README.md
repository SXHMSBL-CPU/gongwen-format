# 一键Word公文格式规范 · Gongwen Format Tool

[![自检CI](https://github.com/SXHMSBL-CPU/gongwen-format/actions/workflows/selftest.yml/badge.svg)](https://github.com/SXHMSBL-CPU/gongwen-format/actions/workflows/selftest.yml)
[![License](https://img.shields.io/badge/license-Apache--2.0-blue.svg)](LICENSE)
[![Platform](https://img.shields.io/badge/platform-Windows%2010%2F11-lightgrey.svg)]()
[![Python](https://img.shields.io/badge/python-3.9%2B-blue.svg)]()
![自检](https://img.shields.io/badge/%E8%87%AA%E6%A3%80-170%20%2B%2049%20%2B%2046%20%E9%A1%B9%E9%80%9A%E8%BF%87-brightgreen)

> **一键把 Word 文档排成标准公文。** 按 **GB/T 9704—2012《党政机关公文格式》** 逐条落地：
> A4 与页边距、每面 22 行、四层序号字体、主送机关顶格、成文日期右空四字、页码一字线……
> 也支持按公司自有规范排版。**纯本地处理，不联网、不上传。**

![主界面](docs/screenshot-main.png)

**处理前后对照**（左：手工排版　右：一键规范）

![处理前后对照](docs/compare.png)

<!-- 待补：docs/demo.gif（10 秒操作动图，需要录屏） -->
<!-- 其余预览：docs/screenshot-settings.png（设置对话框）、docs/screenshot-about.png（关于）、docs/screenshot-theme-b/c.png（另两套配色） -->

---

## 为什么值得用

| 手动调格式 | 本工具 |
| --- | --- |
| 一篇公文调字体/行距/页码 10–20 分钟，还容易漏项 | 整个文件夹批量处理，几秒完成 |
| 页边距、每面行数、页码一字线靠经验 | **逐条对着国标实现并自动校验**（见下表） |
| 改错了要重来 | 处理前自动备份到 `_backup`，随时还原 |
| 在线工具要上传文件 | **全程本地，不联网** |

这不是一个"凭感觉排版"的脚本：仓库自带 **170 项引擎自检 + 49 项 Word 渲染校验 + 46 项国标专项校验**，
包括"首页是否恰好 22 行""每行是否 28 字""页码是否 4 号宋体加一字线"这类必须实测才能确认的项目。

---

## 国标条款落地情况（GB/T 9704—2012）

| 条款 | 要求 | 实现 |
| --- | --- | --- |
| 5.2.1 | 天头 37±1、订口 28±1mm，版心 156×225mm | ✅ 自动设置 A4 与四边页边距 |
| 5.2.2 | 各要素一般用 3 号仿宋体字 | ✅ |
| 5.2.3 | 每面 22 行、每行 28 字、撑满版心 | ✅ 22 行经 Word 实测；28 字可一键开启 |
| 5.2.4 | 文字颜色均为黑色 | ✅ 清除彩色字 |
| 7.3.1 | 标题 2 号小标宋体字、居中 | ✅ |
| 7.3.2 | 主送机关标题下空一行、居左顶格 | ✅ 自动识别 |
| 7.3.3 | 正文 3 号仿宋；一/二/三/四层分别黑体/楷体/仿宋/仿宋 | ✅ 含「（1）」第四层 |
| 7.3.5 | 署名与成文日期（加盖／不加盖印章两种编排） | ✅ 按文本宽度自动计算右空字数 |
| 7.3.5.4 | 成文日期用阿拉伯数字 | ✅ `二〇二五年三月一日` → `2025年3月1日` |
| 7.5 | 页码 4 号半角宋体加一字线，单页居右空一字、双页居左空一字 | ✅ |

未实现（属版头/版记要素，本工具只管版心内文字排版）：红头、发文字号、签发人、版记、附件说明、印章图片。

---

## 快速开始

### 方式一：下载即用（推荐，无需安装任何环境）

1. 下载 `一键Word公文格式规范.exe`（约 18 MB，Windows 10/11）
2. 双击 → ① 选规范标准 → ② 选文件或文件夹 → 点「开始处理」
3. 原文件自动备份到同目录 `_backup`

📥 **GitHub Releases（永久有效）**：<https://github.com/SXHMSBL-CPU/gongwen-format/releases>
📥 **国内下载（蓝奏云，免登录取件）**：<https://wwats.lanzoum.com/ikquD4kcrzuj>　密码：`gopo`

> 首次运行若被杀软误报：这是 PyInstaller 单文件打包的常见现象，加白名单即可；也可从源码自行打包（见下）。

### 方式二：从源码运行

```bash
pip install -r requirements.txt
python gui.py                                            # 图形界面
python word_format.py "D:\文档" --profile gb9704 --dry-run   # 命令行演练
```

### 方式三：命令行

```bash
# 只体检，不改动
python word_format.py "D:\公文" --inspect

# 按国标正式处理（原地覆盖 + 自动备份）
python word_format.py "D:\公文" --profile gb9704

# 按公司规范处理，输出到新目录（原文件不动）
python word_format.py "D:\公文" --profile company --outdir "D:\已规范"

# 严格每行 28 字
python word_format.py "D:\公文" --profile gb9704 --chars-per-line 28

# 查看全部参数
python word_format.py --help
python word_format.py --list-profiles
```

---

## 常见问题

**必须装 Word 吗？**
处理 `.docx` 不需要；只有把 `.doc` 旧格式转成 `.docx` 时才调用本机 Word。

**支持 macOS / Linux 吗？**
目前主要面向 Windows（`.doc` 转换依赖 Word COM）。核心排版逻辑跨平台，欢迎 PR。

**字体会不会缺？**
工具只引用字体名，**不附带也不提供任何字体文件**。请确认本机已安装**有合法授权**的方正小标宋简体、黑体、楷体_GB2312、仿宋_GB2312、宋体。

**会上传我的文档吗？**
不会。程序不联网，全部处理在本机完成。

**会不会改坏我的文件？**
正式处理前自动备份到 `_backup` 文件夹；也可先用「演练」模式跑一遍（不写文件）。建议仍自行保留原件。

**处理完目录里多出 `_backup` 和 `_format_report_*.json`？**
`_backup` 是自动备份（可随时还原，确认无误后自行删除）；JSON 报告默认不生成，需在设置里勾选或命令行加 `--report`。

---

## 自检与验证

```bash
python selftest.py            # 170 项：字体/字号/缩进/行距/表格/落款/页码/编号/幂等性/内容保护…
python verify_in_word.py      #  49 项：用本机 Word 打开结果，核对真实渲染值（需 Windows + Word）
python verify_gb_in_word.py   #  46 项：国标专项（版心尺寸、首页 22 行、每行 28 字…）
python gui.py --selftest      #  界面流程与布局审计
python build_exe.py           #  自行打包 exe（需 pip install pyinstaller）
```

---

## 目录结构

| 文件 | 说明 |
| --- | --- |
| `gui.py` | 图形界面（双击 `启动-Word格式规范.bat` 即用） |
| `word_format.py` | 核心引擎 + 命令行（两套标准档案都在这里） |
| `使用说明.txt` | **纯文本使用说明**（双击即看，适合随 exe 一起分发） |
| `使用说明.html` | **网页版使用说明**（浏览器打开，图文排版、可打印） |
| `规范说明.md` | 详细技术说明与国标条款对照（开发者/维护者看） |
| `规范配置示例.json` | 自定义规范（改字体/字号/层级/落款/表头/页码，不用改代码） |
| `build_exe.py` / `打包exe.bat` | 打包免安装 exe |
| `selftest.py` / `verify_*.py` | 自动校验脚本 |
| `示例输出/` | 同一份样例按两套规范处理后的成品，可直接打开对比 |

---

## 贡献

欢迎提 Issue 与 PR。请附上**可复现的最小文档**或**截图对照**；涉及排版规则的改动，请同时补充 `selftest.py` 的断言。

## 免责声明

本工具会批量改写所选文档（正式处理前自动备份）。使用前请自行确认文件已备份，作者不对使用本工具造成的数据损失承担责任。
本工具**不向被处理的文档写入任何作者信息**，输出文档保持规范要求的公文要素与格式。

## 许可

本项目以 [Apache License 2.0](LICENSE) 开源，**可自由使用、传播及商业使用**，请保留本署名与出处（见 [NOTICE](NOTICE)）。

## 商标声明

Microsoft Word 是微软公司（Microsoft Corporation）的注册商标。本工具与微软公司无关，
也不受其认可或赞助；名称中的 "Word" 仅用于说明本工具处理 `.docx` 文档格式。

---

作者：**不了的传说**　抖音号 `dyrkfcbeufuj`　微信号 `cn_sbl`
更多信息见抖音号 `dyrkfcbeufuj`、微信号 `cn_sbl`
