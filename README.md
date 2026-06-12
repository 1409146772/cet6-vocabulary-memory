# CET-6 Vocabulary Memory

一个基于 Claude Code Skill 的**英语六级（CET-6）词汇学习与记录工具**。查询单词时自动提供词根词缀拆解、词源逻辑、记忆技巧和拓展延伸，并将单词自动记录到 Excel 表格中，支持去重和更新。

## 功能特性

- **智能词汇讲解**：对 CET-6 单词进行深度解析，包括音标、中文释义、词根词缀拆解、词源逻辑、记忆技巧和相关词汇拓展
- **自动 Excel 记录**：将查询过的单词自动写入按日期分页的 Excel 工作簿，包含单词（A 列）、音标（B 列）、中文意思（H 列）
- **全局去重**：跨整个工作簿检测已存在的单词，避免重复记录；重复查询时自动更新音标和释义
- **范围过滤**：仅记录 CET-6 范围内的词汇，超出范围的词会友好提示

## 项目结构

```
cet6-vocabulary-memory/
├── SKILL.md                    # Skill 定义与工作流说明
├── README.md                   # 项目说明文档
├── scripts/
│   └── log_cet6_word.py        # Excel 日志记录脚本
├── agents/
│   └── openai.yaml             # Agent 接口定义
└── .claude/
    └── settings.local.json     # 本地权限配置
```

## 依赖

- **Python 3.8+**
- **[openpyxl](https://openpyxl.readthedocs.io/)**：用于 Excel 文件的读写操作

```bash
pip install openpyxl
```

## 使用方法

### 1. 安装 Skill

将本目录放置在 `.trae-cn/skills/` 下，Claude Code 会自动识别并加载该 Skill。

### 2. 查询单词

在与 Claude Code 对话时，直接询问 CET-6 单词即可触发 Skill。例如：

> "explain the word 'adapt'"

> "讲解一下 'sustainable' 这个六级单词"

Skill 会自动：
1. 判断单词是否属于 CET-6 范围
2. 用中文进行完整的词汇讲解
3. 调用脚本将单词记录到 Excel

### 3. Excel 记录脚本

脚本 `scripts/log_cet6_word.py` 可独立使用：

```bash
# 使用默认工作簿路径记录单词
python scripts/log_cet6_word.py --word adapt --phonetic "/əˈdæpt/" --meaning "适应；改编；调整"

# 指定自定义工作簿
python scripts/log_cet6_word.py --word adapt --phonetic "/əˈdæpt/" --meaning "适应；改编；调整" --workbook "D:/词汇记录.xlsx"

# 指定日期（默认为当天）
python scripts/log_cet6_word.py --word adapt --date "2026-06-10"

# 指定 Sheet 名称
python scripts/log_cet6_word.py --word adapt --sheet-name "复习"
```

**脚本行为**：
| 场景 | 行为 |
|------|------|
| 工作簿不存在 | 自动创建 |
| 单词不存在 | 追加新行，返回 `added` |
| 单词已存在 | 不追加，仅更新音标和释义列，返回 `exists` |
| 单词格式非法 | 返回 `invalid` 及错误信息 |

**默认工作簿路径**：`C:\Users\<用户名>\Documents\英语学习\六级单词记录.xlsx`

## 讲解格式

每次单词查询会输出以下五个部分：

1. **基础展示** — 音标和核心中文释义
2. **词根词缀拆解** — 拆分前缀/词根/后缀，解释来源含义
3. **词源逻辑** — 解释字面结构如何演变为实际含义
4. **记忆技巧** — 1-2 个简单易行的记忆方法
5. **拓展延伸** — 3-6 个相关 CET-6 词汇，附简要拆解

## 配置

### 权限配置

`.claude/settings.local.json` 已配置允许执行 Python 脚本：

```json
{
  "permissions": {
    "allow": [
      "Bash(python *)"
    ]
  }
}
```

### 修改默认工作簿路径

编辑 `scripts/log_cet6_word.py` 中的 `DEFAULT_WORKBOOK` 变量：

```python
DEFAULT_WORKBOOK = Path(r"你的自定义路径.xlsx")
```

## License

MIT
