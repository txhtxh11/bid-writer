# bid-writer — OpenClaw 投标书智能生成技能

> 上传招标文件 + 历史标书 → AI 解析需求 → 自动适配生成新投标书 .docx，含废标检查

## ✨ 功能

- 📖 **解析招标文件** → 自动提取项目名、编号、★条款、技术要求
- 🔍 **对比旧标书** → AI 判断哪些内容需要改
- ✏️ **精准适配** → 直接在旧标书 .docx 上替换文字，格式/图片/排版 100% 保留
- 🔎 **废标检查** → 自动检测盖章页、★响应、占位符、旧名残留等 16 项

## 📦 安装

### 一键安装（推荐）

在 OpenClaw 聊天中发送：

> 请帮我安装 bid-writer 技能：
> git clone https://github.com/txhtxh11/bid-writer.git 到 skills 目录
> pip install python-docx pdfplumber pypdf

或手动执行：

```bash
# Mac / Linux
cd ~/.openclaw/workspace/skills
git clone https://github.com/txhtxh11/bid-writer.git
pip install python-docx pdfplumber pypdf

# Windows (PowerShell)
cd $env:USERPROFILE\.openclaw\workspace\skills
git clone https://github.com/txhtxh11/bid-writer.git
pip install python-docx pdfplumber pypdf
```

### 准备知识库

```bash
# 编辑公司信息
nano bid-writer/references/company.md

# 放入历史中标标书
cp 旧投标书.docx bid-writer/knowledge/past_bids/
```

## 🚀 使用

### 在 OpenClaw 中使用（推荐）

```
上传招标文件 + 旧投标书
→ "根据这个招标文件，用旧标书适配生成新应答书"
→ AI 自动解析、对比、替换、检查 → 输出
```

### 独立命令行使用（不依赖 AI）

```bash
# 解析招标文件
python scripts/bid_cli.py analyze-tender 招标文件.docx

# 手写替换规则 rules.json
# {"replacements": {"旧项目": "新项目", "旧公司": "新公司", ...}}

# 适配旧标书
python scripts/bid_cli.py adapt 旧标书.docx rules.json -o 新标书.docx

# 废标检查
python scripts/bid_cli.py check 新标书.docx
```

## 📁 文件结构

```
bid-writer/
├── SKILL.md                 # 技能工作流定义
├── scripts/
│   ├── bid_cli.py           # ⭐ 独立 CLI 工具（不依赖 AI）
│   ├── adapt_bid.py         #    精准文本替换
│   ├── create_bid.py        #    从知识库生成
│   ├── bid_check.py         #    废标检查
│   ├── docx_extract.py      #    DOCX 结构化提取
│   └── pdf_extract.py       #    PDF 文本提取
├── knowledge/               # 📦 知识库（你自己的标书内容）
│   ├── 01_公司介绍.docx
│   ├── 02_服务方案.docx
│   ├── ...
│   └── README.md
├── references/
│   └── company.md           # 公司信息模板
└── templates/               # DOCX 模板（可选）
```

## 🔧 依赖

- Python 3.8+
- python-docx
- pdfplumber（可选，PDF 解析）
- pypdf（可选，PDF 降级方案）

## ⚠️ 安全规则

技能内置安全约束：
- ❌ 禁止直接复制旧项目名/旧甲方名
- ❌ 禁止编造资质、案例
- ❌ 禁止保留其他公司名称
- ✅ 不确定内容标注 `[待补充]`

## 📄 License

MIT
