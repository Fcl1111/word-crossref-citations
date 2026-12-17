# word-crossref-citations

一个面向 AI Coding Agent（支持 **Antigravity / Claude Code / Cursor / Codex** 等支持 `SKILL.md` 的客户端）的通用技能包：自动分析 Word（`.docx`）论文或开题报告正文，识别需要引用文献的位置、核验真实文献元数据、按 **GB/T 7714-2015** 生成编号参考文献列表，并在 Word 中写入**真正的动态交叉引用域（`REF` 域 + 书签 + 自动编号）**。

## 核心特性

- **零破坏保排版**：直接基于 OOXML（`lxml`）精确修改，完整保留原 Word 的表格结构、公式（OMML）、图片、页眉页脚、目录与样式，且强制另存为新文件不覆盖原稿。
- **支持表格型文档**：不仅支持普通毕业论文 `.docx`，同样支持高校常见的“表格型开题报告表”。
- **真正的 Word 交叉引用**：正文插入标准 `REF _Ref... \r \h` 域（支持 `Ctrl+点击` 跳转、上标/平排可选），后续增删文献后在 Word 中 `Ctrl+A` → `F9` 即可自动刷新全部编号。
- **编号冲突防护**：当原文档已存在 `word/numbering.xml`（例如包含项目符号列表）时，自动分配全新 `abstractNumId` 与 `numId`，彻底避免参考文献前变成黑点（`•`）的问题。
- **内置自动化自检**：生成后自动校验 XML 完整性、编号格式为 `decimal '[%1]'`、无悬空 `REF` 域、无未引用文献、且首次出现顺序严格为 `1..N`。

## 目录结构

```text
word-crossref-citations/
├── SKILL.md                              # Agent Skill 主指令文件
├── scripts/
│   ├── inspect_docx.py                   # 提取 .docx 正文与表格段落及定位 ID
│   └── insert_crossrefs.py               # 根据 JSON 配置注入书签、编号列表与 REF 交叉引用域并自动校验
├── references/
│   └── gbt7714-2015.md                   # GB/T 7714-2015 顺序编码制格式速查
├── examples/
│   └── citations_config.example.json     # 配置文件示例
├── LICENSE
└── README.md
```

## 安装与使用

### 1. 环境依赖
```bash
pip install lxml
```

### 2. 安装为 Agent Skill
方法一：与Agent对话说要下载https://github.com/Fcl1111/word-crossref-citations地址的skill

方法二：
将本仓库克隆或复制到对应客户端的 `skills/` 目录：

- **Antigravity（全局）**：`~/.gemini/config/skills/word-crossref-citations/`
- **Antigravity（项目级）**：`<your-project>/.agents/skills/word-crossref-citations/`
- **Claude Code**：`~/.claude/skills/word-crossref-citations/` 或 `<your-project>/.claude/skills/word-crossref-citations/`

安装后，直接对 Agent 说类似指令即可触发：
> “请帮我给 `开题报告.docx` 自动判断需要引用文献的位置，匹配真实文献并插入 Word 交叉引用参考文献，优先参考当前目录的 `paper.pdf`，按 GB/T 7714-2015 格式输出为 `开题报告_含交叉引用.docx`。”

### 3. 命令行单独调用脚本
```bash
# 第一步：查看文档段落结构与 location ID
python scripts/inspect_docx.py input.docx --out inspect.txt

# 第二步：准备 citations.json（参考 examples/citations_config.example.json），执行注入与校验
python scripts/insert_crossrefs.py --input input.docx --config citations.json --output output.docx
```

## License

MIT
