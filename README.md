# academic-paper-word

学术课程论文（Word）技能：用一份 Markdown 写内容，用脚本渲染成"改一个字都不用再调格式"的课程论文 `.docx`。

格式由模板和脚本保证，内容永远来自你的材料——脚本不编造任何数字、结论或参考文献。

## 是什么

- **输入**：一份受控子集的 Markdown（`论文.md`）
- **输出**：符合论文规范的 Word 文档
  - 封面、摘要、目录（摘要/目录罗马数字页码，正文阿拉伯数字重新编号）
  - 章 / 节 / 条三级标题（黑体、小2 / 小3 / 4号，行距与段前段后固定）
  - 正文宋体小4、首行缩进 2 字符、1.25 倍行距、两端对齐
  - 三线表（无左右边线）、表题在上、图题在下、按章编号
  - 公式居中 + 编号右端对齐（真 OMML，可在 Word 里双击编辑）
  - GB/T 7714—2015 顺序编码制参考文献，悬挂缩进
- **附带体检**：`--check` 会查编号断号、图表未被正文引用、中文混半角标点、关键词个数等

## 环境

```bash
pip install python-docx latex2mathml lxml pywin32
```

`--final` 会用 Word COM 更新目录域与页码，需要本机安装 Microsoft Word。

## 快速开始

```powershell
$S = "$env:USERPROFILE\.doubao\skills\academic-paper-word"   # 改成你的实际路径

# 1. 生成样式模板（仓库未附带二进制模板，首次使用必须先跑这一步）
python "$S\scripts\build_template.py"

# 2. 体检 Markdown
python "$S\scripts\md2docx.py" examples\demo.md --check

# 3. 渲染最终 docx（自动更新目录与页码）
python "$S\scripts\md2docx.py" examples\demo.md -o demo.docx --final
```

## 目录结构

```
academic-paper-word/
├── SKILL.md                  # 技能主文档：路线选择、Markdown 子集、规范速查、红线
├── assets/                   # 样式模板（需用 build_template.py 生成，未纳入版本库）
├── examples/demo.md          # 可直接改写的范文骨架
├── references/
│   ├── format-spec.md        # 规范条款全表（字号、编号、GB/T 7714 六种文献格式、数字用法）
│   └── md-spec.md            # Markdown 子集细则与常见坑
└── scripts/
    ├── build_template.py     # 生成样式模板（改版式只改这里）
    ├── md2docx.py            # 解析 md、体检、渲染、可选 --final 更新域
    └── postprocess.py        # 单独更新目录 / 页码
```

## 关于二进制文件

仓库只包含文本源码。以下文件由脚本生成，未纳入版本库：

| 文件 | 重新生成方式 |
|---|---|
| `assets/paper-template.docx` | `python scripts/build_template.py` |
| `examples/demo.docx` | `python scripts/md2docx.py examples/demo.md -o examples/demo.docx --final` |
| `examples/demo.pdf` | 从 demo.docx 另存为 PDF，或 `scripts/postprocess.py` 后手动导出 |
| `examples/fig3-1.png` | 示例插图，可自行替换 `examples/demo.md` 里的图片路径 |

## 使用路线

| 做法 | 结论 |
|---|---|
| 先写 md，再手工排 Word | ✗ 排版逐段设字号/行距/缩进，一篇 6 页论文 1–2 小时，改一次重排一次 |
| **写 md（受控子集）→ 脚本渲染 docx** | ✓ 默认路线：内容一次生成，格式零手工，改版只改模板 |
| 直接在 Word 里写 | ✗ 除"只改已成型文档"外不采用 |

## 规范来源

哈工大研究生学位论文写作指南 2021 版（理工类 / 人文社科类）+ 一般课程论文模板。

## License

MIT
