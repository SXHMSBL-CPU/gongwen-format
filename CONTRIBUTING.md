# 参与贡献

感谢你愿意改进这个工具。下面几条能大幅提高合并效率。

## 提交 Issue

提之前请先搜一下是否已有同类问题。提的时候请带上：

- **Windows 版本**与是否安装了 Word（`.doc` 转换依赖 Word）
- **工具版本**（界面「关于」里，或命令行 `python word_format.py --version`）
- **最小复现文档**：能体现问题的最小 `.docx`（脱敏后可贴），或截图对照
- **期望结果**与**实际结果**各一句话

排版类问题请说明依据的条款，例如「GB/T 9704—2012 7.5 页码：数字左右各放一条一字线」。

## 提交 Pull Request

```bash
# 环境：Python 3.9+；打包需要 Windows
pip install -r requirements.txt
pip install pyinstaller        # 仅打包时需要

# 改完先跑一遍自检
python selftest.py
python verify_in_word.py       # 需要 Windows + 已安装 Word
python verify_gb_in_word.py
python gui.py --selftest
```

硬要求：

1. **涉及排版规则的改动，必须同时补 `selftest.py` 的断言**（没有断言的行为变更不予合并）。
2. **不要引入新的运行时依赖**；确有必要时在 PR 里说明理由，并核对它的许可证是否与 Apache-2.0 兼容。
3. **不要提交 `exe/`、`_backup/`、`界面配置.json`、`_format_report_*.json`**（`.gitignore` 已排除）。
4. **不要附带任何字体文件**（方正小标宋简体等为商业字体）。
5. 保持处理**幂等**：同一份文档重复运行结果不叠加、不变形。

## 代码结构

| 文件 | 职责 |
| --- | --- |
| `word_format.py` | 核心引擎：两套标准档案（`PROFILES`）、段落/表格/页面/页码格式化、命令行 |
| `gui.py` | 图形界面（tkinter，高 DPI 自适应，三套配色） |
| `selftest.py` | 引擎自检：造违规样例逐项断言 OOXML 结果 |
| `verify_in_word.py` | 用本机 Word 打开结果，核对真实渲染值 |
| `verify_gb_in_word.py` | GB/T 9704 专项（版心尺寸、首页 22 行、每行 28 字…） |
| `build_exe.py` | 打包免安装 exe（含文件属性里的版权/作者信息） |

新增一套规范（档案）的做法：在 `PROFILES` 里加一个 `Profile`，给齐 `levels`（各级字体字号）、
`line_pt`、`table_style`、`page_setup`、`signature_mode` 等字段即可，无需改引擎。

## 许可

提交贡献即表示你同意以 [Apache License 2.0](LICENSE) 发布你的改动。
